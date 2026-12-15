/* Paperless – Belege, Buchungen, Rechnungen & OneDrive-Sync für Kleinunternehmer
 * Reines HTML/JS, keine Abhängigkeiten. Daten liegen lokal in IndexedDB und werden
 * optional über Microsoft Graph in den App-Ordner von OneDrive synchronisiert.
 */
'use strict';

/* ======================= Hilfsfunktionen ======================= */
const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => [...root.querySelectorAll(sel)];
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
const EUR = new Intl.NumberFormat('de-DE', { style: 'currency', currency: 'EUR' });
const fmtEUR = (cents) => EUR.format((cents || 0) / 100);
const fmtNum = (cents) => ((cents || 0) / 100).toFixed(2).replace('.', ',');
const todayISO = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
const fmtDate = (iso) => (iso ? iso.split('-').reverse().join('.') : '');
const addDays = (iso, n) => { const d = new Date(iso + 'T12:00:00'); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); };
const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const PAYMENT = { bar: 'Bar', karte: 'Karte', ueberweisung: 'Überweisung', paypal: 'PayPal', sonstige: 'Sonstige' };

/** "12,50" / "12.50" / "1.234,5" → Cent (Integer) */
function parseEUR(str) {
  if (typeof str === 'number') return Math.round(str * 100);
  let s = String(str || '').replace(/[€\s]/g, '');
  if (!s) return 0;
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
  const n = parseFloat(s);
  return Number.isFinite(n) ? Math.round(n * 100) : 0;
}
function parseQty(str) { const n = parseFloat(String(str || '').replace(',', '.')); return Number.isFinite(n) ? n : 0; }

function toast(msg, ms = 2600) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove('show'), ms);
}

/* ======================= IndexedDB ======================= */
const STORES = ['transactions', 'invoices', 'receipts'];
let dbp;
function db() {
  if (!dbp) dbp = new Promise((res, rej) => {
    // Interner Datenbankname bleibt 'belegbox', damit vorhandene Daten erhalten bleiben.
    const r = indexedDB.open('belegbox', 1);
    r.onupgradeneeded = () => {
      const d = r.result;
      for (const s of STORES) d.createObjectStore(s, { keyPath: 'id' });
      d.createObjectStore('blobs');
      d.createObjectStore('kv');
    };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
  return dbp;
}
async function tx(store, mode, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const t = d.transaction(store, mode);
    const out = fn(t.objectStore(store));
    t.oncomplete = () => res(out && 'result' in out ? out.result : out);
    t.onerror = () => rej(t.error);
    t.onabort = () => rej(t.error);
  });
}
const idbGetAll = (s) => tx(s, 'readonly', (o) => o.getAll());
const idbPut = (s, v, k) => tx(s, 'readwrite', (o) => (k === undefined ? o.put(v) : o.put(v, k)));
const idbGet = (s, k) => tx(s, 'readonly', (o) => o.get(k));
const idbDel = (s, k) => tx(s, 'readwrite', (o) => o.delete(k));

/* ======================= Zustand ======================= */
const DEFAULT_SETTINGS = {
  id: 'settings', updatedAt: 0,
  name: '', owner: '', street: '', zip: '', city: '', phone: '', email: '', web: '',
  taxNo: '', vatId: '', iban: '', bic: '', bank: '',
  kleinunternehmer: true, invoicePrefix: 'RE', paymentDays: 14,
  footerNote: 'Vielen Dank für Ihren Einkauf!',
  // Logos: alle je verwendeten Logos bleiben erhalten, damit alte Rechnungen unverändert bleiben
  logos: {}, logoId: null, logoOnBon: true,
  expenseCategories: ['Wareneinkauf', 'Material & Zubehör', 'Standgebühren', 'Fahrtkosten', 'Werbung', 'Verpackung & Porto', 'Büro & Software', 'Telefon & Internet', 'Gebühren & Bank', 'Sonstige Ausgaben'],
  incomeCategories: ['Verkauf / Erlöse', 'Dienstleistung', 'Sonstige Einnahmen'],
};
const DEFAULT_DEVICE = { deviceCode: 'A', clientId: '', tenant: 'common', bonWidth: '80' };
/** Client-ID der Microsoft-App-Registrierung „Paperless“. Sie ist nicht geheim, sie benennt nur die App.
 *  Ist sie gesetzt, entfällt die Eingabe in den Einstellungen. */
const OD_CLIENT_DEFAULT = 'f347e32a-ff3a-417c-a1c5-e850fcc2bc20';
const odClientId = () => OD_CLIENT_DEFAULT || state.device.clientId;

const state = {
  transactions: new Map(), invoices: new Map(), receipts: new Map(),
  settings: { ...DEFAULT_SETTINGS }, device: { ...DEFAULT_DEVICE },
  year: new Date().getFullYear(),
};
const live = (store) => [...state[store].values()].filter((r) => !r.deleted);

async function loadAll() {
  for (const s of STORES) {
    const all = await idbGetAll(s);
    state[s] = new Map(all.map((r) => [r.id, r]));
  }
  state.settings = { ...DEFAULT_SETTINGS, ...((await idbGet('kv', 'settings')) || {}) };
  state.device = { ...DEFAULT_DEVICE, ...((await idbGet('kv', 'device')) || {}) };
}

/** Speichert einen Datensatz (setzt updatedAt) und stößt die Synchronisierung an. */
async function save(store, rec, { touch = true } = {}) {
  if (touch) rec.updatedAt = Date.now();
  await idbPut(store, rec);
  state[store].set(rec.id, rec);
  if (touch) Sync.schedule();
  return rec;
}
async function softDelete(store, id) {
  const rec = state[store].get(id);
  if (!rec) return;
  rec.deleted = true;
  await save(store, rec);
}
async function saveSettings(patch) {
  state.settings = { ...state.settings, ...patch, id: 'settings', updatedAt: Date.now() };
  await idbPut('kv', state.settings, 'settings');
  Sync.schedule();
}
async function saveDevice(patch) {
  state.device = { ...state.device, ...patch };
  await idbPut('kv', state.device, 'device');
}

/* ======================= Belege / Bilder ======================= */
const urlCache = new Map();
async function receiptURL(id) {
  if (urlCache.has(id)) return urlCache.get(id);
  let blob = await idbGet('blobs', id);
  if (!blob) return null;
  const mime = state.receipts.get(id)?.mime;
  if (mime && blob.type !== mime) blob = new Blob([blob], { type: mime });
  const url = URL.createObjectURL(blob);
  urlCache.set(id, url);
  return url;
}
/** Lädt Bild-URLs nach dem Rendern in alle <img data-receipt="id"> */
async function hydrateImages(root = document) {
  for (const img of $$('img[data-receipt]', root)) {
    const url = await receiptURL(img.dataset.receipt);
    if (url) img.src = url; else img.alt = 'Bild wird synchronisiert…';
  }
}

/** Verkleinert ein Foto auf max. 1800 px (lange Kante) als JPEG */
async function compressImage(file, maxSide = 1800, quality = 0.8) {
  let bmp;
  try { bmp = await createImageBitmap(file, { imageOrientation: 'from-image' }); }
  catch {
    bmp = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = URL.createObjectURL(file); });
  }
  const w0 = bmp.width, h0 = bmp.height;
  const scale = Math.min(1, maxSide / Math.max(w0, h0));
  const w = Math.round(w0 * scale), h = Math.round(h0 * scale);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  c.getContext('2d').drawImage(bmp, 0, 0, w, h);
  const blob = await new Promise((res) => c.toBlob(res, 'image/jpeg', quality));
  return { blob, w, h };
}

const MAX_PDF_MB = 20;
const isPDF = (r) => r?.mime === 'application/pdf';
const receiptExt = (r) => (isPDF(r) ? 'pdf' : 'jpg');
async function addReceiptFromFile(file, transactionId = null) {
  const id = uid();
  const tx = transactionId ? state.transactions.get(transactionId) : null;
  const rec = { id, transactionId, date: tx?.date || todayISO(), createdAt: Date.now(), note: '' };
  if (file.type === 'application/pdf' || /\.pdf$/i.test(file.name || '')) {
    if (file.size > MAX_PDF_MB * 1024 * 1024) throw new Error(`Die PDF ist größer als ${MAX_PDF_MB} MB.`);
    await idbPut('blobs', new Blob([file], { type: 'application/pdf' }), id);
    Object.assign(rec, { mime: 'application/pdf', name: file.name || 'Beleg.pdf', size: file.size });
  } else {
    const { blob, w, h } = await compressImage(file);
    await idbPut('blobs', blob, id);
    Object.assign(rec, { mime: 'image/jpeg', w, h });
  }
  await save('receipts', rec);
  return rec;
}
const receiptsOf = (txId) => live('receipts').filter((r) => r.transactionId === txId).sort((a, b) => a.createdAt - b.createdAt);
/** Beleg ist "offen", wenn er keiner (existierenden) Buchung zugeordnet ist */
const isUnassigned = (r) => { const t = r.transactionId && state.transactions.get(r.transactionId); return !t || t.deleted; };

/** Zentrale Foto-Aufnahme: ctx = { txId } hängt an Buchung an, sonst neue Buchung */
let captureCtx = null;
function capture(source = 'camera', ctx = null) {
  captureCtx = ctx;
  const input = source === 'camera' ? $('#camera-input') : $('#gallery-input');
  input.value = '';
  input.click();
}
async function onPicked(e) {
  const file = e.target.files?.[0];
  if (!file) return;
  const ctx = captureCtx; captureCtx = null;
  try {
    toast('Beleg wird gespeichert…');
    const rec = await addReceiptFromFile(file, ctx?.txId || null);
    if (ctx?.onDone) ctx.onDone(rec);
    else location.hash = `#/buchung/neu?receipt=${rec.id}`;
    toast('Beleg gespeichert ✓');
  } catch (err) {
    console.error(err); toast(err.message?.includes('PDF') ? err.message : 'Datei konnte nicht verarbeitet werden.', 4000);
  }
}

/* ======================= Berechnungen ======================= */
function invoiceTotals(inv) {
  const groups = {};
  let gross = 0;
  for (const it of inv.items) {
    const line = Math.round(parseQty(it.qty) * it.price);
    gross += line;
    const rate = inv.ku ? 0 : Number(it.vat || 0);
    groups[rate] = (groups[rate] || 0) + line;
  }
  const vat = Object.entries(groups).map(([rate, g]) => {
    const r = Number(rate); const net = Math.round(g / (1 + r / 100));
    return { rate: r, gross: g, net, tax: g - net };
  });
  const net = vat.reduce((s, v) => s + v.net, 0);
  return { gross, net, vat };
}
function nextInvoiceNumber(date = todayISO()) {
  const p = state.settings.invoicePrefix || 'RE';
  const year = date.slice(0, 4);
  const code = (state.device.deviceCode || '').toUpperCase();
  const base = `${p}-${year}-${code}`;
  let max = 0;
  for (const inv of state.invoices.values()) {
    if (inv.number?.startsWith(base)) {
      const n = parseInt(inv.number.slice(base.length), 10);
      if (n > max) max = n;
    }
  }
  return base + String(max + 1).padStart(4, '0');
}
function yearTx(year) { return live('transactions').filter((t) => t.date?.startsWith(String(year))); }
function sumBy(list, type) { return list.filter((t) => t.type === type).reduce((s, t) => s + t.amount, 0); }
function yearsAvailable() {
  const ys = new Set([new Date().getFullYear()]);
  for (const t of live('transactions')) ys.add(+t.date.slice(0, 4));
  for (const i of live('invoices')) ys.add(+i.date.slice(0, 4));
  return [...ys].sort((a, b) => b - a);
}

/* ======================= Router ======================= */
const view = () => $('#view');
function route() {
  const [path, qs] = (location.hash.slice(2) || 'uebersicht').split('?');
  const params = Object.fromEntries(new URLSearchParams(qs || ''));
  const [name, id] = path.split('/');
  const routes = {
    uebersicht: renderOverview, buchungen: renderBookings, buchung: renderBookingForm,
    belege: renderReceipts, beleg: renderReceipt,
    rechnungen: renderInvoices, rechnung: renderInvoice, einstellungen: renderSettings,
  };
  const fn = routes[name] || renderOverview;
  const nav = { buchung: 'buchungen', belege: 'buchungen', beleg: 'buchungen', rechnung: 'rechnungen' }[name] || name;
  $$('.bottomnav a').forEach((a) => a.classList.toggle('active', a.dataset.nav === nav));
  window.scrollTo(0, 0);
  Promise.resolve(fn(id, params)).then(() => hydrateImages(view())).catch((e) => { console.error(e); view().innerHTML = `<div class="card">Fehler: ${esc(e.message)}</div>`; });
}
const rerender = () => route();

/* ======================= Ansicht: Übersicht ======================= */
function yearSelect(sel) {
  return `<select id="year" style="width:auto">${yearsAvailable().map((y) => `<option ${y === sel ? 'selected' : ''}>${y}</option>`).join('')}</select>`;
}
function renderOverview() {
  const y = state.year, s = state.settings;
  const list = yearTx(y);
  const inc = sumBy(list, 'income'), exp = sumBy(list, 'expense');
  const prevInc = sumBy(yearTx(y - 1), 'income');
  const noReceipt = list.filter((t) => t.type === 'expense' && receiptsOf(t.id).length === 0);
  const openReceipts = live('receipts').filter(isUnassigned);
  const openInvoices = live('invoices').filter((i) => !i.paid && !i.cancelled);

  // Monatsdiagramm
  const m = Array.from({ length: 12 }, () => ({ i: 0, e: 0 }));
  for (const t of list) { const mi = +t.date.slice(5, 7) - 1; if (t.type === 'income') m[mi].i += t.amount; else m[mi].e += t.amount; }
  const max = Math.max(1, ...m.flatMap((x) => [x.i, x.e]));
  const W = 600, H = 170, gw = W / 12, bw = gw * 0.32;
  const bars = m.map((x, k) => {
    const hi = (x.i / max) * (H - 24), he = (x.e / max) * (H - 24), gx = k * gw + gw * 0.15;
    return `<rect x="${gx}" y="${H - 18 - hi}" width="${bw}" height="${hi}" rx="3" fill="var(--income)"><title>${MONTHS[k]} Einnahmen ${fmtEUR(x.i)}</title></rect>
            <rect x="${gx + bw + 2}" y="${H - 18 - he}" width="${bw}" height="${he}" rx="3" fill="var(--expense)"><title>${MONTHS[k]} Ausgaben ${fmtEUR(x.e)}</title></rect>
            <text x="${k * gw + gw / 2}" y="${H - 3}" font-size="11" text-anchor="middle" fill="var(--muted)">${MONTHS[k].slice(0, 3)}</text>`;
  }).join('');

  // Ausgaben nach Kategorie
  const cats = {};
  for (const t of list.filter((t) => t.type === 'expense')) cats[t.category] = (cats[t.category] || 0) + t.amount;
  const catRows = Object.entries(cats).sort((a, b) => b[1] - a[1]);
  const catMax = Math.max(1, ...catRows.map((c) => c[1]));

  // Kleinunternehmergrenzen (§ 19 UStG ab 2025: Vorjahr ≤ 25.000 €, laufendes Jahr ≤ 100.000 €)
  const bar = (val, lim) => { const p = Math.min(100, (val / lim) * 100); return `<div class="progress ${p >= 100 ? 'bad' : p >= 80 ? 'warn' : ''}"><div style="width:${p}%"></div></div>`; };
  const ku = s.kleinunternehmer ? `
    <div class="card">
      <h3>Kleinunternehmergrenze (§ 19 UStG)</h3>
      <div class="small muted" style="margin-top:6px">Umsatz ${y}: <b class="num">${fmtEUR(inc)}</b> von 100.000 €</div>${bar(inc, 10000000)}
      <div class="small muted" style="margin-top:10px">Umsatz ${y - 1}: <b class="num">${fmtEUR(prevInc)}</b> von 25.000 €</div>${bar(prevInc, 2500000)}
      ${prevInc > 2500000 ? `<p class="small expense">Vorjahresumsatz über 25.000 € – die Kleinunternehmerregelung gilt für ${y} voraussichtlich nicht mehr. Bitte mit Steuerberatung klären.</p>` : ''}
      ${inc > 10000000 ? `<p class="small expense">100.000 € überschritten – ab diesem Umsatz entfällt die Regelung sofort.</p>` : ''}
    </div>` : '';

  const recent = live('transactions').sort((a, b) => b.date.localeCompare(a.date) || b.updatedAt - a.updatedAt).slice(0, 5);

  view().innerHTML = `<div class="stack">
    <div class="row between"><h2>Finanzübersicht</h2>${yearSelect(y)}</div>
    <div class="kpis">
      <div class="kpi"><div class="label">Einnahmen</div><div class="value income">${fmtEUR(inc)}</div></div>
      <div class="kpi"><div class="label">Ausgaben</div><div class="value expense">${fmtEUR(exp)}</div></div>
      <div class="kpi"><div class="label">Gewinn</div><div class="value">${fmtEUR(inc - exp)}</div></div>
    </div>
    <div class="quick">
      <button class="primary" data-act="photo"><span class="ico">📷</span>Beleg fotografieren</button>
      <button data-go="#/rechnung/neu"><span class="ico">🧾</span>Rechnung erstellen</button>
      <button data-go="#/buchung/neu"><span class="ico">✏️</span>Buchung erfassen</button>
    </div>
    ${!s.name ? `<a class="card warn" style="display:block;text-decoration:none;color:inherit" href="#/einstellungen">⚠️ Bitte zuerst deine <b>Firmendaten</b> eintragen – sie erscheinen auf jeder Rechnung.</a>` : ''}
    ${openReceipts.length ? `<a class="card warn" style="display:block;color:inherit" href="#/belege?filter=offen">📎 ${openReceipts.length} Beleg(e) noch keiner Buchung zugeordnet</a>` : ''}
    ${noReceipt.length ? `<a class="card warn" style="display:block;color:inherit" href="#/buchungen?ohneBeleg=1">🧾 ${noReceipt.length} Ausgabe(n) in ${y} ohne Beleg</a>` : ''}
    ${openInvoices.length ? `<a class="card warn" style="display:block;color:inherit" href="#/rechnungen">⏳ ${openInvoices.length} Rechnung(en) noch nicht bezahlt (${fmtEUR(openInvoices.reduce((a, i) => a + invoiceTotals(i).gross, 0))})</a>` : ''}
    <div class="card chart">
      <div class="row between"><h3>Monatsverlauf ${y}</h3><div class="legend"><span><i style="background:var(--income)"></i>Einnahmen</span><span><i style="background:var(--expense)"></i>Ausgaben</span></div></div>
      <svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Einnahmen und Ausgaben pro Monat">${bars}</svg>
    </div>
    ${ku}
    <div class="card">
      <h3>Ausgaben nach Kategorie</h3>
      <div class="bars" style="margin-top:8px">${catRows.length ? catRows.map(([c, v]) => `<div class="bar-row"><span>${esc(c)}</span><div class="b"><div style="width:${(v / catMax) * 100}%"></div></div><span class="num">${fmtEUR(v)}</span></div>`).join('') : '<p class="muted small">Noch keine Ausgaben in diesem Jahr.</p>'}</div>
    </div>
    <div>
      <div class="row between"><h3>Letzte Buchungen</h3><a href="#/buchungen" class="small">Alle anzeigen</a></div>
      <ul class="list" style="margin-top:8px">${recent.length ? recent.map(txItem).join('') : '<li class="empty">Noch keine Buchungen. Fotografiere deinen ersten Beleg! 📷</li>'}</ul>
    </div>
  </div>`;
  $('#year').onchange = (e) => { state.year = +e.target.value; rerender(); };
  bindCommon();
}

function txItem(t) {
  const recs = receiptsOf(t.id);
  const thumb = !recs.length ? `<span class="thumb">${t.type === 'income' ? '💶' : '🧾'}</span>`
    : isPDF(recs[0]) ? '<span class="thumb pdf">PDF</span>' : `<img class="thumb" data-receipt="${recs[0].id}" alt="">`;
  const inv = t.invoiceId && state.invoices.get(t.invoiceId);
  const flags = [
    inv ? `<span class="badge">${esc(inv.number)}</span>` : '',
    t.type === 'expense' && !recs.length ? '<span class="badge warn">ohne Beleg</span>' : '',
  ].join(' ');
  return `<li><a class="item" href="#/buchung/${t.id}">${thumb}
    <div class="main"><div class="title">${esc(t.description || t.category)}</div><div class="sub">${fmtDate(t.date)} · ${esc(t.category)} · ${PAYMENT[t.payment] || ''} ${flags}</div></div>
    <div class="amt ${t.type}">${t.type === 'expense' ? '−' : '+'}${fmtEUR(t.amount)}</div></a></li>`;
}

function bindCommon(root = view()) {
  $$('[data-go]', root).forEach((b) => (b.onclick = () => (location.hash = b.dataset.go)));
  $$('[data-act=photo]', root).forEach((b) => (b.onclick = () => capture('camera')));
  $$('.receipts img[data-receipt], img.zoom', root).forEach((img) => (img.onclick = () => openLightbox(img.src)));
  $$('[data-pdf]', root).forEach((el) => (el.onclick = (e) => { e.preventDefault(); openPDF(el.dataset.pdf); }));
}
/** Vorschau-Kachel für einen Beleg: Foto oder PDF-Symbol */
function receiptTile(r, { link = false } = {}) {
  if (!isPDF(r)) return `<img data-receipt="${r.id}" alt="Beleg"${link ? ' style="cursor:pointer"' : ''}>`;
  return `<span class="pdf-tile" ${link ? '' : `data-pdf="${r.id}"`} title="${esc(r.name || 'PDF')}"><b>PDF</b><small>${esc(r.name || 'Beleg.pdf')}</small></span>`;
}
async function openPDF(id) {
  const url = await receiptURL(id);
  if (!url) { toast('PDF wird noch synchronisiert…'); return; }
  const w = window.open(url, '_blank');
  if (!w) location.href = url;
}
function openLightbox(src) { const lb = $('#lightbox'); $('img', lb).src = src; lb.hidden = false; }

/* ======================= Ansicht: Buchungen ======================= */
function renderBookings(_, params) {
  const f = { year: params.year || String(state.year), month: params.month || '', type: params.type || '', q: params.q || '', ohneBeleg: params.ohneBeleg === '1' };
  let list = live('transactions').filter((t) => t.date.startsWith(f.year));
  if (f.month) list = list.filter((t) => t.date.slice(5, 7) === f.month);
  if (f.type) list = list.filter((t) => t.type === f.type);
  if (f.ohneBeleg) list = list.filter((t) => t.type === 'expense' && !receiptsOf(t.id).length);
  if (f.q) { const q = f.q.toLowerCase(); list = list.filter((t) => `${t.description} ${t.category} ${fmtNum(t.amount)}`.toLowerCase().includes(q)); }
  list.sort((a, b) => b.date.localeCompare(a.date) || b.updatedAt - a.updatedAt);

  let html = '', lastM = '';
  for (const t of list) {
    const m = t.date.slice(0, 7);
    if (m !== lastM) { if (lastM) html += '</ul>'; html += `<div class="month-head">${MONTHS[+m.slice(5) - 1]} ${m.slice(0, 4)}</div><ul class="list">`; lastM = m; }
    html += txItem(t);
  }
  if (lastM) html += '</ul>';
  const inc = sumBy(list, 'income'), exp = sumBy(list, 'expense');

  view().innerHTML = `<div class="stack">
    <div class="row between"><div class="seg"><a class="active" href="#/buchungen">Buchungen</a><a href="#/belege">Belege</a></div>
      <button class="btn primary" data-go="#/buchung/neu">+ Buchung</button></div>
    <div class="card"><form id="filter" class="stack">
      <div class="grid2">
        <select name="year">${yearsAvailable().map((y) => `<option ${String(y) === f.year ? 'selected' : ''}>${y}</option>`).join('')}</select>
        <select name="month"><option value="">Alle Monate</option>${MONTHS.map((n, i) => { const v = String(i + 1).padStart(2, '0'); return `<option value="${v}" ${v === f.month ? 'selected' : ''}>${n}</option>`; }).join('')}</select>
        <select name="type"><option value="">Einnahmen & Ausgaben</option><option value="income" ${f.type === 'income' ? 'selected' : ''}>Nur Einnahmen</option><option value="expense" ${f.type === 'expense' ? 'selected' : ''}>Nur Ausgaben</option></select>
        <input name="q" type="search" placeholder="Suchen…" value="${esc(f.q)}">
      </div>
      <label class="check"><input type="checkbox" name="ohneBeleg" value="1" ${f.ohneBeleg ? 'checked' : ''}> Nur Ausgaben ohne Beleg</label>
    </form></div>
    <div class="row between small"><span class="muted">${list.length} Buchung(en)</span><span><span class="income">+${fmtEUR(inc)}</span> · <span class="expense">−${fmtEUR(exp)}</span></span></div>
    <div>${html || '<ul class="list"><li class="empty">Keine Buchungen gefunden.</li></ul>'}</div>
  </div>`;
  const form = $('#filter');
  const apply = () => {
    const p = new URLSearchParams();
    for (const [k, v] of new FormData(form)) if (v) p.set(k, v);
    state.year = +form.year.value;
    history.replaceState(null, '', `#/buchungen?${p}`); rerender();
  };
  form.onchange = apply;
  form.q.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); apply(); } };
  bindCommon();
}

/* ======================= Ansicht: Buchung bearbeiten ======================= */
function renderBookingForm(id, params) {
  const isNew = id === 'neu';
  const existing = !isNew && state.transactions.get(id);
  if (!isNew && (!existing || existing.deleted)) { view().innerHTML = '<div class="card">Buchung nicht gefunden.</div>'; return; }
  const t = existing ? { ...existing } : { id: uid(), type: params.type || 'expense', date: todayISO(), amount: 0, category: '', description: '', payment: 'bar', note: '' };
  const draftId = t.id;
  // Beim Anlegen per Kamera: Beleg der Entwurfs-Buchung zuordnen
  if (isNew && params.receipt) {
    const r = state.receipts.get(params.receipt);
    if (r && isUnassigned(r)) { r.transactionId = draftId; save('receipts', r); }
  }
  const s = state.settings;
  const cats = (type) => (type === 'income' ? s.incomeCategories : s.expenseCategories);
  const inv = t.invoiceId && state.invoices.get(t.invoiceId);
  const descs = [...new Set(live('transactions').map((x) => x.description).filter(Boolean))].slice(-200);

  view().innerHTML = `<form id="txform" class="stack">
    <div class="row between"><h2>${isNew ? 'Neue Buchung' : 'Buchung bearbeiten'}</h2>${inv ? `<a class="badge" href="#/rechnung/${inv.id}">Rechnung ${esc(inv.number)}</a>` : ''}</div>
    <div class="card stack">
      <div class="typeswitch">
        <label><input type="radio" name="type" value="expense" ${t.type === 'expense' ? 'checked' : ''}><span>− Ausgabe</span></label>
        <label><input type="radio" name="type" value="income" ${t.type === 'income' ? 'checked' : ''}><span>+ Einnahme</span></label>
      </div>
      <label class="field">Betrag (brutto, €)<input class="amount" name="amount" inputmode="decimal" placeholder="0,00" value="${t.amount ? fmtNum(t.amount) : ''}" required ${isNew ? 'autofocus' : ''}></label>
      <div class="grid2">
        <label class="field">Datum<input type="date" name="date" value="${esc(t.date)}" required></label>
        <label class="field">Zahlungsart<select name="payment">${Object.entries(PAYMENT).map(([k, v]) => `<option value="${k}" ${k === t.payment ? 'selected' : ''}>${v}</option>`).join('')}</select></label>
      </div>
      <label class="field">Kategorie<select name="category" id="cat"></select></label>
      <label class="field">Beschreibung<input name="description" list="descs" placeholder="z. B. Standgebühr Flohmarkt Mauerpark" value="${esc(t.description)}"></label>
      <datalist id="descs">${descs.map((d) => `<option value="${esc(d)}">`).join('')}</datalist>
      <label class="field">Notiz<textarea name="note">${esc(t.note || '')}</textarea></label>
    </div>
    <div class="card stack">
      <div class="row between"><h3>Belege</h3><div class="row"><button type="button" class="btn small" id="cam">📷 Foto</button><button type="button" class="btn small" id="gal">📄 Datei / PDF</button></div></div>
      <div class="receipts" id="rlist"></div>
    </div>
    <div class="btn-row">
      <button class="btn primary" type="submit">Speichern</button>
      <button class="btn" type="button" id="cancel">Abbrechen</button>
      ${!isNew ? '<button class="btn danger" type="button" id="del">Löschen</button>' : ''}
    </div>
  </form>`;

  const form = $('#txform');
  const fillCats = () => {
    const type = form.type.value, list = cats(type);
    const cur = t.category && list.includes(t.category) ? t.category : (t.type === type && t.category) || list[0];
    $('#cat').innerHTML = [...new Set([...list, cur])].map((c) => `<option ${c === cur ? 'selected' : ''}>${esc(c)}</option>`).join('');
  };
  fillCats();
  $$('input[name=type]', form).forEach((r) => (r.onchange = () => { t.type = form.type.value; fillCats(); }));

  const drawReceipts = async () => {
    const recs = receiptsOf(draftId);
    $('#rlist').innerHTML = recs.length
      ? recs.map((r) => `<div class="r">${receiptTile(r)}<button type="button" class="x" data-unlink="${r.id}" title="Beleg entfernen">✕</button></div>`).join('')
      : '<p class="muted small">Noch kein Beleg. Für Ausgaben solltest du immer einen Beleg ablegen.</p>';
    await hydrateImages($('#rlist'));
    bindCommon($('#rlist'));
    $$('[data-unlink]').forEach((b) => (b.onclick = async () => {
      const choice = confirm('Beleg von der Buchung lösen?\n\nOK = lösen (bleibt unter „Belege“ erhalten)\nAbbrechen = nichts tun');
      if (!choice) return;
      const r = state.receipts.get(b.dataset.unlink); r.transactionId = null; await save('receipts', r); drawReceipts();
    }));
  };
  drawReceipts();
  const ctx = { txId: draftId, onDone: () => drawReceipts() };
  $('#cam').onclick = () => capture('camera', ctx);
  $('#gal').onclick = () => capture('gallery', ctx);

  form.onsubmit = async (e) => {
    e.preventDefault();
    const fd = Object.fromEntries(new FormData(form));
    const amount = parseEUR(fd.amount);
    if (amount <= 0) { toast('Bitte einen Betrag eingeben.'); form.amount.focus(); return; }
    const rec = { ...(existing || {}), id: draftId, type: fd.type, date: fd.date, amount, category: fd.category, description: fd.description.trim(), payment: fd.payment, note: fd.note.trim(), invoiceId: t.invoiceId || null };
    await save('transactions', rec);
    for (const r of receiptsOf(draftId)) if (r.date !== rec.date) { r.date = rec.date; await save('receipts', r); }
    state.year = +rec.date.slice(0, 4);
    toast('Buchung gespeichert ✓');
    history.length > 1 ? history.back() : (location.hash = '#/buchungen');
  };
  $('#cancel').onclick = async () => {
    if (isNew) for (const r of receiptsOf(draftId)) { r.transactionId = null; await save('receipts', r); }
    history.back();
  };
  if ($('#del')) $('#del').onclick = async () => {
    if (inv && !inv.cancelled) { alert('Diese Buchung gehört zu einer Rechnung. Bitte die Rechnung stornieren.'); return; }
    if (!confirm('Buchung wirklich löschen? Zugeordnete Belege bleiben unter „Belege“ erhalten.')) return;
    for (const r of receiptsOf(draftId)) { r.transactionId = null; await save('receipts', r); }
    await softDelete('transactions', draftId);
    toast('Buchung gelöscht'); location.hash = '#/buchungen';
  };
}

/* ======================= Ansicht: Belege ======================= */
function renderReceipts(_, params) {
  const filter = params.filter || 'alle';
  let list = live('receipts').sort((a, b) => b.createdAt - a.createdAt);
  if (filter === 'offen') list = list.filter(isUnassigned);
  view().innerHTML = `<div class="stack">
    <div class="row between"><div class="seg"><a href="#/buchungen">Buchungen</a><a class="active" href="#/belege">Belege</a></div>
      <div class="row"><button class="btn" id="gal">📄 Datei / PDF</button><button class="btn primary" id="cam">📷 Foto</button></div></div>
    <div class="seg"><a href="#/belege" class="${filter === 'alle' ? 'active' : ''}">Alle (${live('receipts').length})</a><a href="#/belege?filter=offen" class="${filter === 'offen' ? 'active' : ''}">Ohne Buchung (${live('receipts').filter(isUnassigned).length})</a></div>
    <p class="small muted">Tipp: Fotografiere Belege direkt beim Einkauf. Du kannst sie auch später einer Buchung zuordnen.</p>
    <div class="receipts gallery">${list.map((r) => {
      const t = !isUnassigned(r) && state.transactions.get(r.transactionId);
      return `<a class="r" href="#/beleg/${r.id}">${receiptTile(r, { link: true })}
        <span class="tag badge ${t ? '' : 'warn'}">${t ? fmtEUR(t.amount) : 'offen'}</span></a>`;
    }).join('') || '<p class="muted">Keine Belege vorhanden.</p>'}</div>
  </div>`;
  const quick = { onDone: () => rerender() };
  $('#cam').onclick = () => capture('camera', quick);
  $('#gal').onclick = () => capture('gallery', quick);
}

function renderReceipt(id) {
  const r = state.receipts.get(id);
  if (!r || r.deleted) { view().innerHTML = '<div class="card">Beleg nicht gefunden.</div>'; return; }
  const t = !isUnassigned(r) && state.transactions.get(r.transactionId);
  const candidates = live('transactions').filter((x) => x.id !== r.transactionId).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 100);
  view().innerHTML = `<div class="stack">
    <div class="row between"><h2>Beleg</h2><button class="btn small" onclick="history.back()">Zurück</button></div>
    <div class="card" style="text-align:center">${isPDF(r)
      ? `<div class="pdf-big"><div class="pdf-tile big"><b>PDF</b></div><div><b>${esc(r.name || 'Beleg.pdf')}</b>${r.size ? `<div class="small muted">${(r.size / 1024 / 1024).toFixed(1).replace('.', ',')} MB</div>` : ''}</div><button class="btn primary" data-pdf="${r.id}">PDF öffnen</button></div>`
      : `<img class="zoom" data-receipt="${r.id}" alt="Beleg" style="max-width:100%;max-height:60vh;border-radius:8px;cursor:zoom-in">`}</div>
    <div class="card stack">
      <div class="small muted">${isPDF(r) ? 'Hochgeladen' : 'Aufgenommen'} am ${new Date(r.createdAt).toLocaleString('de-DE')}</div>
      ${t ? `<div>Zugeordnet zu: <ul class="list" style="margin-top:6px">${txItem(t)}</ul></div>` : `
        <button class="btn primary" data-go="#/buchung/neu?receipt=${r.id}">+ Neue Buchung mit diesem Beleg</button>
        ${candidates.length ? `<div class="row"><select id="assign" class="grow">${candidates.map((x) => `<option value="${x.id}">${fmtDate(x.date)} · ${esc(x.description || x.category)} · ${fmtEUR(x.amount)}</option>`).join('')}</select><button class="btn" id="doassign">Zuordnen</button></div>` : ''}`}
      <label class="field">Notiz<input id="rnote" value="${esc(r.note || '')}" placeholder="z. B. Quittung Baumarkt"></label>
      <div class="btn-row">
        ${t ? '<button class="btn" id="unlink">Zuordnung lösen</button>' : ''}
        <a class="btn" id="dl" download="${esc(isPDF(r) ? r.name || `beleg-${r.date}.pdf` : `beleg-${r.date}.jpg`)}">⬇︎ Herunterladen</a>
        <button class="btn danger" id="del">Löschen</button>
      </div>
    </div>
  </div>`;
  bindCommon();
  receiptURL(r.id).then((u) => u && ($('#dl').href = u));
  $('#rnote').onchange = async (e) => { r.note = e.target.value; await save('receipts', r); toast('Gespeichert'); };
  if ($('#doassign')) $('#doassign').onclick = async () => { r.transactionId = $('#assign').value; r.date = state.transactions.get(r.transactionId).date; await save('receipts', r); toast('Zugeordnet ✓'); rerender(); };
  if ($('#unlink')) $('#unlink').onclick = async () => { r.transactionId = null; await save('receipts', r); rerender(); };
  $('#del').onclick = async () => {
    if (!confirm('Beleg endgültig löschen? Belege müssen i. d. R. 8–10 Jahre aufbewahrt werden.')) return;
    await softDelete('receipts', r.id); await idbDel('blobs', r.id); urlCache.delete(r.id);
    toast('Beleg gelöscht'); history.back();
  };
}

/* ======================= Ansicht: Rechnungen ======================= */
function renderInvoices() {
  const list = live('invoices').sort((a, b) => b.date.localeCompare(a.date) || b.number.localeCompare(a.number));
  view().innerHTML = `<div class="stack">
    <div class="row between"><h2>Rechnungen</h2><button class="btn primary" data-go="#/rechnung/neu">+ Neue Rechnung</button></div>
    <ul class="list">${list.length ? list.map((i) => {
      const tot = invoiceTotals(i).gross;
      const status = i.cancelled ? '<span class="badge bad">storniert</span>' : i.paid ? '<span class="badge">bezahlt</span>' : '<span class="badge warn">offen</span>';
      return `<li><a class="item" href="#/rechnung/${i.id}"><span class="thumb">🧾</span>
        <div class="main"><div class="title">${esc(i.number)} ${status}</div><div class="sub">${fmtDate(i.date)} · ${esc(i.customer?.name || 'Barverkauf')}</div></div>
        <div class="amt" style="${i.cancelled ? 'text-decoration:line-through;color:var(--muted)' : ''}">${fmtEUR(tot)}</div></a></li>`;
    }).join('') : '<li class="empty">Noch keine Rechnungen erstellt.</li>'}</ul>
  </div>`;
  bindCommon();
}

function renderInvoice(id, params) {
  if (id === 'neu') return renderInvoiceForm(params);
  const inv = state.invoices.get(id);
  if (!inv || inv.deleted) { view().innerHTML = '<div class="card">Rechnung nicht gefunden.</div>'; return; }
  const t = inv.transactionId && state.transactions.get(inv.transactionId);
  view().innerHTML = `<div class="stack">
    <div class="row between"><h2>${esc(inv.number)}</h2><button class="btn small" data-go="#/rechnungen">Alle Rechnungen</button></div>
    <div class="btn-row">
      <button class="btn primary" id="pbon">🖨️ Bon drucken</button>
      <button class="btn primary" id="pa4">🖨️ A4 drucken / PDF</button>
      ${navigator.share ? '<button class="btn" id="share">📤 Teilen</button>' : ''}
    </div>
    <div class="invoice-preview">${invoiceHTML(inv, 'a4')}</div>
    <div class="card stack">
      <div class="row between"><span>Status</span><span>${inv.cancelled ? '<span class="badge bad">storniert</span>' : inv.paid ? `<span class="badge">bezahlt am ${fmtDate(inv.paidDate || inv.date)}</span>` : '<span class="badge warn">offen</span>'}</span></div>
      ${t && !t.deleted ? `<div>Buchung: <ul class="list" style="margin-top:6px">${txItem(t)}</ul></div>` : ''}
      <div class="btn-row">
        ${!inv.paid && !inv.cancelled ? '<button class="btn primary" id="paid">Als bezahlt markieren</button>' : ''}
        <button class="btn" id="copy">Als Vorlage kopieren</button>
        ${!inv.cancelled ? '<button class="btn danger" id="storno">Stornieren</button>' : ''}
      </div>
      <p class="small muted">Rechnungen werden nach dem Erstellen nicht mehr verändert (GoBD). Bei Fehlern: stornieren und neu erstellen.</p>
    </div>
  </div>`;
  bindCommon();
  $('#pa4').onclick = () => printInvoice(inv, 'a4');
  $('#pbon').onclick = () => printInvoice(inv, 'bon');
  if ($('#share')) $('#share').onclick = () => shareInvoice(inv);
  if ($('#paid')) $('#paid').onclick = async () => {
    const d = prompt('Zahlungsdatum (TT.MM.JJJJ):', fmtDate(todayISO()));
    if (!d) return;
    const [dd, mm, yy] = d.split('.');
    const iso = `${yy}-${mm?.padStart(2, '0')}-${dd?.padStart(2, '0')}`;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) { toast('Ungültiges Datum'); return; }
    inv.paid = true; inv.paidDate = iso;
    await createInvoiceBooking(inv);
    await save('invoices', inv); toast('Zahlung gebucht ✓'); rerender();
  };
  $('#copy').onclick = () => { sessionStorage.setItem('invoiceTemplate', JSON.stringify({ customer: inv.customer, items: inv.items, payment: inv.payment, note: inv.note })); location.hash = '#/rechnung/neu?vorlage=1'; };
  if ($('#storno')) $('#storno').onclick = async () => {
    if (!confirm(`Rechnung ${inv.number} stornieren? Die zugehörige Einnahme wird entfernt.`)) return;
    inv.cancelled = true; inv.cancelledAt = todayISO();
    if (inv.transactionId) await softDelete('transactions', inv.transactionId);
    await save('invoices', inv); toast('Rechnung storniert'); rerender();
  };
  if (params.print) { history.replaceState(null, '', `#/rechnung/${id}`); setTimeout(() => printInvoice(inv, params.print), 300); }
}

async function createInvoiceBooking(inv) {
  const tot = invoiceTotals(inv).gross;
  const t = { id: inv.transactionId || uid(), type: 'income', date: inv.paidDate || inv.date, amount: tot, category: state.settings.incomeCategories[0] || 'Verkauf / Erlöse', description: `Rechnung ${inv.number}${inv.customer?.name ? ' – ' + inv.customer.name : ''}`, payment: inv.payment, note: '', invoiceId: inv.id };
  inv.transactionId = t.id;
  await save('transactions', t);
}

function renderInvoiceForm(params) {
  const s = state.settings;
  const tpl = params.vorlage ? JSON.parse(sessionStorage.getItem('invoiceTemplate') || '{}') : {};
  const items = tpl.items?.length ? tpl.items.map((i) => ({ ...i })) : [{ desc: '', qty: '1', price: 0, vat: 19 }];
  const knownItems = [...new Set(live('invoices').flatMap((i) => i.items.map((x) => x.desc)).filter(Boolean))];
  const prices = {}; for (const i of live('invoices')) for (const x of i.items) prices[x.desc] = x.price;
  const ku = s.kleinunternehmer;

  view().innerHTML = `<form id="invform" class="stack">
    <div class="row between"><h2>Neue Rechnung</h2><span class="badge">${esc(nextInvoiceNumber())}</span></div>
    ${!s.name ? '<a class="card warn" style="display:block;color:inherit" href="#/einstellungen">⚠️ Firmendaten fehlen noch – bitte in den Einstellungen ergänzen.</a>' : ''}
    <div class="card stack">
      <h3>Positionen <span class="small muted">(${ku ? 'Endpreise' : 'Bruttopreise inkl. USt.'})</span></h3>
      <div class="items" id="items"></div>
      <datalist id="itemnames">${knownItems.map((d) => `<option value="${esc(d)}">`).join('')}</datalist>
      <button type="button" class="btn small" id="additem">+ Position</button>
      <div id="totals"></div>
    </div>
    <div class="card stack">
      <div class="grid2">
        <label class="field">Rechnungsdatum<input type="date" name="date" value="${todayISO()}" required></label>
        <label class="field">Zahlungsart<select name="payment">${Object.entries(PAYMENT).map(([k, v]) => `<option value="${k}" ${k === (tpl.payment || 'bar') ? 'selected' : ''}>${v}</option>`).join('')}</select></label>
      </div>
      <label class="check"><input type="checkbox" name="paid" ${tpl.payment && tpl.payment !== 'bar' ? '' : 'checked'}> Betrag bereits erhalten</label>
    </div>
    <details class="card" ${tpl.customer?.name ? 'open' : ''}>
      <summary><b>Kunde</b> <span class="small muted">(optional bei Beträgen bis 250 €)</span></summary>
      <div class="stack" style="margin-top:10px">
        <label class="field">Name / Firma<input name="cname" value="${esc(tpl.customer?.name || '')}"></label>
        <label class="field">Anschrift<textarea name="caddr" placeholder="Straße Nr.&#10;PLZ Ort">${esc(tpl.customer?.address || '')}</textarea></label>
      </div>
    </details>
    <div class="card"><label class="field">Hinweis auf der Rechnung<textarea name="note" placeholder="optional">${esc(tpl.note || '')}</textarea></label></div>
    <div class="btn-row">
      <button class="btn primary" type="submit" value="bon">Erstellen & Bon drucken</button>
      <button class="btn primary" type="submit" value="a4">Erstellen & A4 drucken</button>
      <button class="btn" type="submit" value="">Nur erstellen</button>
    </div>
  </form>`;

  const form = $('#invform');
  const drawItems = () => {
    $('#items').innerHTML = `<div class="item-row head ${ku ? '' : 'vat'}"><span>Artikel</span><span>Menge</span><span>Preis €</span>${ku ? '' : '<span>USt.</span>'}<span></span></div>` +
      items.map((it, k) => `<div class="item-row ${ku ? '' : 'vat'}" data-k="${k}">
        <input data-f="desc" list="itemnames" placeholder="Artikel" value="${esc(it.desc)}">
        <input data-f="qty" inputmode="decimal" value="${esc(it.qty)}">
        <input data-f="price" inputmode="decimal" placeholder="0,00" value="${it.price ? fmtNum(it.price) : ''}">
        ${ku ? '' : `<select data-f="vat">${[19, 7, 0].map((r) => `<option value="${r}" ${+it.vat === r ? 'selected' : ''}>${r} %</option>`).join('')}</select>`}
        <button type="button" class="del" data-del="${k}" aria-label="Position entfernen">✕</button></div>`).join('');
    drawTotals();
  };
  const drawTotals = () => {
    const t = invoiceTotals({ items, ku });
    $('#totals').innerHTML = `${ku ? '' : t.vat.map((v) => `<div class="row between small muted"><span>darin ${v.rate} % USt.</span><span class="num">${fmtEUR(v.tax)}</span></div>`).join('')}
      <div class="total-line"><span>Gesamt</span><span class="num">${fmtEUR(t.gross)}</span></div>`;
  };
  $('#items').oninput = (e) => {
    const row = e.target.closest('[data-k]'); if (!row) return;
    const it = items[+row.dataset.k], f = e.target.dataset.f;
    if (f === 'price') it.price = parseEUR(e.target.value); else if (f === 'vat') it.vat = +e.target.value; else it[f] = e.target.value;
    if (f === 'desc' && prices[it.desc] && !it.price) { it.price = prices[it.desc]; row.querySelector('[data-f=price]').value = fmtNum(it.price); }
    drawTotals();
  };
  $('#items').onchange = $('#items').oninput;
  $('#items').onclick = (e) => { const k = e.target.dataset.del; if (k !== undefined) { items.splice(+k, 1); if (!items.length) items.push({ desc: '', qty: '1', price: 0, vat: 19 }); drawItems(); } };
  $('#additem').onclick = () => { items.push({ desc: '', qty: '1', price: 0, vat: 19 }); drawItems(); $$('#items [data-f=desc]').pop().focus(); };
  form.payment.onchange = () => { form.paid.checked = form.payment.value === 'bar' || form.payment.value === 'karte'; };
  drawItems();

  form.onsubmit = async (e) => {
    e.preventDefault();
    const printMode = e.submitter?.value || '';
    const clean = items.filter((i) => i.desc.trim() && i.price > 0 && parseQty(i.qty) > 0).map((i) => ({ desc: i.desc.trim(), qty: String(i.qty).replace('.', ','), price: i.price, vat: ku ? 0 : +i.vat }));
    if (!clean.length) { toast('Bitte mindestens eine Position mit Preis eingeben.'); return; }
    const fd = Object.fromEntries(new FormData(form));
    const inv = {
      id: uid(), number: nextInvoiceNumber(fd.date), date: fd.date,
      customer: { name: fd.cname.trim(), address: fd.caddr.trim() },
      items: clean, payment: fd.payment, paid: !!fd.paid, paidDate: fd.paid ? fd.date : null,
      dueDate: fd.paid ? null : addDays(fd.date, +s.paymentDays || 14),
      note: fd.note.trim(), ku, seller: sellerSnapshot(), createdAt: Date.now(), transactionId: null,
    };
    if (inv.paid) await createInvoiceBooking(inv);
    await save('invoices', inv);
    sessionStorage.removeItem('invoiceTemplate');
    toast(`Rechnung ${inv.number} erstellt ✓`);
    location.hash = `#/rechnung/${inv.id}${printMode ? '?print=' + printMode : ''}`;
  };
}
function sellerSnapshot() {
  const s = state.settings;
  return { name: s.name, owner: s.owner, street: s.street, zip: s.zip, city: s.city, phone: s.phone, email: s.email, web: s.web, taxNo: s.taxNo, vatId: s.vatId, iban: s.iban, bic: s.bic, bank: s.bank, footerNote: s.footerNote, logoId: s.logoId || null, logoOnBon: s.logoOnBon !== false };
}
const logoURL = (id) => (id && state.settings.logos?.[id]) || null;

/** Logo verkleinern (max. 800 × 400 px), Transparenz bleibt als PNG erhalten. SVGs bleiben unverändert. */
async function prepareLogo(file) {
  if (file.type === 'image/svg+xml') {
    if (file.size > 300 * 1024) throw new Error('Die SVG-Datei ist zu groß (max. 300 KB).');
    return await blobToDataURL(file);
  }
  let bmp;
  try { bmp = await createImageBitmap(file); }
  catch { bmp = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('Bild konnte nicht gelesen werden.')); i.src = URL.createObjectURL(file); }); }
  const scale = Math.min(1, 800 / bmp.width, 400 / bmp.height);
  const w = Math.max(1, Math.round(bmp.width * scale)), h = Math.max(1, Math.round(bmp.height * scale));
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  c.getContext('2d').drawImage(bmp, 0, 0, w, h);
  let url = c.toDataURL('image/png');
  if (url.length > 400 * 1024) url = c.toDataURL('image/webp', 0.9); // sehr große Logos kompakter speichern
  return url;
}

/* ======================= Rechnungs-Layout & Druck ======================= */
function invoiceHTML(inv, mode) {
  const s = inv.seller || sellerSnapshot();
  const t = invoiceTotals(inv);
  const qtyNum = (q) => parseQty(q);
  const paidText = inv.paid
    ? `Betrag ${inv.payment === 'bar' ? 'in bar ' : ''}dankend erhalten${inv.paidDate && inv.paidDate !== inv.date ? ' am ' + fmtDate(inv.paidDate) : ''}.`
    : `Bitte überweisen Sie den Betrag bis zum ${fmtDate(inv.dueDate)}${s.iban ? ` auf das Konto IBAN ${esc(s.iban)}` : ''} unter Angabe der Rechnungsnummer.`;
  const kuText = inv.ku ? 'Gemäß § 19 UStG wird keine Umsatzsteuer berechnet.' : '';
  const taxLine = s.vatId ? `USt-IdNr.: ${esc(s.vatId)}` : s.taxNo ? `Steuernummer: ${esc(s.taxNo)}` : '';
  const stamp = inv.cancelled ? `<div class="stamp">STORNIERT${inv.cancelledAt ? ' ' + fmtDate(inv.cancelledAt) : ''}</div>` : '';

  if (mode === 'bon') {
    const w58 = state.device.bonWidth === '58' ? 'w58' : '';
    return `<div class="inv bon ${w58}">
      <div class="c">${logoURL(s.logoId) && s.logoOnBon !== false ? `<img class="inv-logo" src="${logoURL(s.logoId)}" alt="">` : ''}<div class="biz-name">${esc(s.name || 'Firmenname')}</div>
      ${s.owner && s.owner !== s.name ? esc(s.owner) + '<br>' : ''}${esc(s.street)}<br>${esc(s.zip)} ${esc(s.city)}${s.phone ? '<br>Tel. ' + esc(s.phone) : ''}${taxLine ? '<br>' + taxLine : ''}</div>
      <hr><div class="c"><b>RECHNUNG</b></div>
      <div class="line"><span>Nr.</span><span>${esc(inv.number)}</span></div>
      <div class="line"><span>Datum</span><span>${fmtDate(inv.date)}</span></div>
      ${inv.customer?.name ? `<div>Kunde: ${esc(inv.customer.name)}${inv.customer.address ? '<br>' + esc(inv.customer.address).replace(/\n/g, '<br>') : ''}</div>` : ''}
      <hr>
      ${inv.items.map((i) => `<div>${esc(i.desc)}</div><div class="line"><span class="d">&nbsp; ${esc(i.qty)} x ${fmtNum(i.price)}${inv.ku ? '' : ' (' + i.vat + '%)'}</span><span>${fmtNum(Math.round(qtyNum(i.qty) * i.price))}</span></div>`).join('')}
      <hr>
      <div class="line total"><span>SUMME EUR</span><span>${fmtNum(t.gross)}</span></div>
      ${inv.ku ? '' : t.vat.map((v) => `<div class="line"><span>${v.rate}% USt. auf ${fmtNum(v.net)}</span><span>${fmtNum(v.tax)}</span></div>`).join('')}
      <div class="line"><span>Zahlart</span><span>${PAYMENT[inv.payment] || ''}</span></div>
      <hr>
      ${kuText ? `<div>${kuText}</div>` : ''}
      <div>Leistungsdatum = Rechnungsdatum.</div>
      <div>${paidText}</div>
      ${inv.note ? `<div>${esc(inv.note)}</div>` : ''}
      ${stamp}
      ${s.footerNote ? `<hr><div class="c">${esc(s.footerNote)}</div>` : ''}
    </div>`;
  }

  return `<div class="inv a4">
    <div class="inv-head">
      <div>${logoURL(s.logoId) ? `<img class="inv-logo" src="${logoURL(s.logoId)}" alt="Logo">` : ''}<div class="biz-name">${esc(s.name || 'Firmenname')}</div>${s.owner && s.owner !== s.name ? `<div>Inh. ${esc(s.owner)}</div>` : ''}</div>
      <div style="text-align:right">${esc(s.street)}<br>${esc(s.zip)} ${esc(s.city)}${s.phone ? '<br>' + esc(s.phone) : ''}${s.email ? '<br>' + esc(s.email) : ''}${s.web ? '<br>' + esc(s.web) : ''}</div>
    </div>
    <div class="sender-line">${esc([s.name, s.street, `${s.zip} ${s.city}`].filter((x) => x.trim()).join(' · '))}</div>
    <div class="inv-head">
      <div style="min-height:3.5em">${inv.customer?.name ? `${esc(inv.customer.name)}<br>${esc(inv.customer.address).replace(/\n/g, '<br>')}` : '<span style="color:#666">Barverkauf</span>'}</div>
      <table class="meta"><tr><td>Rechnungs-Nr.:</td><td><b>${esc(inv.number)}</b></td></tr><tr><td>Rechnungsdatum:</td><td>${fmtDate(inv.date)}</td></tr><tr><td>Leistungsdatum:</td><td>${fmtDate(inv.date)}</td></tr></table>
    </div>
    ${stamp}
    <h2 class="doc-title">Rechnung</h2>
    <table class="pos"><thead><tr><th>Pos.</th><th>Bezeichnung</th><th class="r">Menge</th><th class="r">Einzelpreis</th>${inv.ku ? '' : '<th class="r">USt.</th>'}<th class="r">Gesamt</th></tr></thead>
    <tbody>${inv.items.map((i, k) => `<tr><td>${k + 1}</td><td>${esc(i.desc)}</td><td class="r">${esc(i.qty)}</td><td class="r">${fmtEUR(i.price)}</td>${inv.ku ? '' : `<td class="r">${i.vat} %</td>`}<td class="r">${fmtEUR(Math.round(qtyNum(i.qty) * i.price))}</td></tr>`).join('')}</tbody></table>
    <table class="sum">
      ${inv.ku ? '' : `<tr><td>Nettobetrag</td><td class="r">${fmtEUR(t.net)}</td></tr>${t.vat.map((v) => `<tr><td>zzgl. ${v.rate} % USt.</td><td class="r">${fmtEUR(v.tax)}</td></tr>`).join('')}`}
      <tr class="total"><td>Gesamtbetrag</td><td class="r">${fmtEUR(t.gross)}</td></tr>
    </table>
    <div class="notes">
      ${kuText ? `<p>${kuText}</p>` : ''}
      <p>${paidText} Zahlungsart: ${PAYMENT[inv.payment] || ''}.</p>
      ${inv.note ? `<p>${esc(inv.note).replace(/\n/g, '<br>')}</p>` : ''}
      ${s.footerNote ? `<p>${esc(s.footerNote)}</p>` : ''}
    </div>
    <div class="foot">
      <span>${esc(s.name)}${s.owner && s.owner !== s.name ? ', Inh. ' + esc(s.owner) : ''}</span>
      ${taxLine ? `<span>${taxLine}</span>` : ''}
      ${s.bank ? `<span>${esc(s.bank)}</span>` : ''}${s.iban ? `<span>IBAN ${esc(s.iban)}</span>` : ''}${s.bic ? `<span>BIC ${esc(s.bic)}</span>` : ''}
    </div>
  </div>`;
}

function printInvoice(inv, mode) {
  $('#print-area').innerHTML = invoiceHTML(inv, mode);
  let st = $('#page-style');
  if (!st) { st = document.createElement('style'); st.id = 'page-style'; document.head.appendChild(st); }
  st.textContent = mode === 'bon'
    ? '@page { margin: 2mm; }'
    : '@page { size: A4; margin: 18mm 18mm 16mm 22mm; }';
  const old = document.title;
  document.title = `Rechnung ${inv.number}`; // Dateiname beim "Als PDF speichern"
  setTimeout(() => { window.print(); document.title = old; }, 50);
}

async function shareInvoice(inv) {
  const s = inv.seller || sellerSnapshot(), t = invoiceTotals(inv);
  const text = [`Rechnung ${inv.number} vom ${fmtDate(inv.date)}`, s.name, '',
    ...inv.items.map((i) => `${i.qty} x ${i.desc} à ${fmtEUR(i.price)}`), '',
    `Gesamt: ${fmtEUR(t.gross)}`, inv.ku ? 'Gemäß § 19 UStG wird keine Umsatzsteuer berechnet.' : ''].join('\n');
  try { await navigator.share({ title: `Rechnung ${inv.number}`, text }); } catch { /* abgebrochen */ }
}

/* ======================= Ansicht: Einstellungen ======================= */
function renderSettings() {
  const s = state.settings, d = state.device;
  const f = (name, label, extra = '') => `<label class="field">${label}<input name="${name}" value="${esc(s[name])}" ${extra}></label>`;
  view().innerHTML = `<div class="stack">
    <h2>Einstellungen</h2>
    <form id="biz" class="card stack">
      <h3>Firmendaten (erscheinen auf Rechnungen)</h3>
      <div class="logo-box">
        <div class="logo-preview">${logoURL(s.logoId) ? `<img src="${logoURL(s.logoId)}" alt="Logo">` : '<span class="muted small">Kein Logo</span>'}</div>
        <div class="stack grow">
          <div class="btn-row">
            <button type="button" class="btn" id="logo-up">🖼️ ${s.logoId ? 'Logo ändern' : 'Logo hochladen'}</button>
            ${s.logoId ? '<button type="button" class="btn danger" id="logo-del">Entfernen</button>' : ''}
          </div>
          <label class="check small"><input type="checkbox" id="logo-bon" ${s.logoOnBon !== false ? 'checked' : ''}> Logo auch auf dem Bon drucken</label>
          <span class="small muted">PNG, JPG oder SVG. Am besten mit transparentem oder weißem Hintergrund. Das Logo erscheint auf allen neuen Rechnungen.</span>
        </div>
      </div>
      <input type="file" id="logo-input" accept="image/png,image/jpeg,image/webp,image/svg+xml" hidden>
      ${f('name', 'Firmen-/Geschäftsname *', 'required')}
      ${f('owner', 'Inhaber/in (Vor- und Nachname)')}
      ${f('street', 'Straße und Hausnummer')}
      <div class="grid2">${f('zip', 'PLZ', 'inputmode="numeric"')}${f('city', 'Ort')}</div>
      <div class="grid2">${f('phone', 'Telefon', 'type="tel"')}${f('email', 'E-Mail', 'type="email"')}</div>
      ${f('web', 'Website')}
      <div class="grid2">${f('taxNo', 'Steuernummer')}${f('vatId', 'USt-IdNr. (falls vorhanden)')}</div>
      ${f('bank', 'Bank')}
      <div class="grid2">${f('iban', 'IBAN')}${f('bic', 'BIC')}</div>
      <label class="check"><input type="checkbox" name="kleinunternehmer" ${s.kleinunternehmer ? 'checked' : ''}> Kleinunternehmer nach § 19 UStG (keine Umsatzsteuer)</label>
      <div class="grid2">${f('invoicePrefix', 'Rechnungs-Präfix')}${f('paymentDays', 'Zahlungsziel (Tage)', 'type="number" min="0"')}</div>
      ${f('footerNote', 'Text am Rechnungsende')}
      <label class="field">Ausgaben-Kategorien (eine pro Zeile)<textarea name="expenseCategories" rows="6">${esc(s.expenseCategories.join('\n'))}</textarea></label>
      <label class="field">Einnahmen-Kategorien (eine pro Zeile)<textarea name="incomeCategories" rows="3">${esc(s.incomeCategories.join('\n'))}</textarea></label>
      <button class="btn primary">Firmendaten speichern</button>
    </form>

    <form id="dev" class="card stack">
      <h3>Dieses Gerät</h3>
      <p class="small muted">Jedes Gerät bekommt ein eigenes Kürzel. So entstehen auch dann eindeutige, fortlaufende Rechnungsnummern, wenn mehrere Geräte gleichzeitig offline auf dem Flohmarkt verkaufen. Beispiel: <b>${esc(nextInvoiceNumber())}</b></p>
      <div class="grid2">
        <label class="field">Geräte-Kürzel<input name="deviceCode" maxlength="3" value="${esc(d.deviceCode)}" pattern="[A-Za-z0-9]{1,3}"></label>
        <label class="field">Darstellung<select id="theme-select"><option value="auto">Automatisch (wie Handy)</option><option value="light">Hell</option><option value="dark">Dunkel</option></select></label>
        <label class="field">Bon-Drucker Breite<select name="bonWidth"><option value="80" ${d.bonWidth === '80' ? 'selected' : ''}>80 mm</option><option value="58" ${d.bonWidth === '58' ? 'selected' : ''}>58 mm</option></select></label>
      </div>
      <button class="btn">Gerät speichern</button>
    </form>

    <div class="card stack" id="od">${oneDriveCard()}</div>

    <div class="card stack">
      <h3>Export & Datensicherung</h3>
      <div class="row"><span class="grow">Jahr</span>${yearSelect(state.year)}</div>
      <div class="btn-row">
        <button class="btn" id="csv">📄 Buchungen als CSV (EÜR)</button>
        <button class="btn" id="zip">🗂️ Steuer-Paket (ZIP: CSV + Belege)</button>
      </div>
      <div class="btn-row">
        <button class="btn" id="backup">💾 Komplett-Backup (JSON)</button>
        <button class="btn" id="restore">♻️ Backup einspielen</button>
      </div>
      <p class="small muted">Die CSV lässt sich in Excel öffnen und an Steuerbüro oder ELSTER-Hilfsprogramme weitergeben. Hinweis: Diese App ersetzt keine Steuerberatung.</p>
    </div>
    <p class="small muted" style="text-align:center">Paperless · Daten werden lokal auf diesem Gerät gespeichert${odClientId() ? ' und mit OneDrive synchronisiert' : ''}.</p>
  </div>`;

  $('#logo-up').onclick = () => { $('#logo-input').value = ''; $('#logo-input').click(); };
  $('#logo-input').onchange = async (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    try {
      const url = await prepareLogo(file);
      const id = uid();
      await saveSettings({ logos: { ...(state.settings.logos || {}), [id]: url }, logoId: id });
      toast('Logo gespeichert ✓'); rerender();
    } catch (err) { console.error(err); toast(err.message || 'Logo konnte nicht verarbeitet werden.', 4000); }
  };
  if ($('#logo-del')) $('#logo-del').onclick = async () => {
    if (!confirm('Logo entfernen? Bereits erstellte Rechnungen behalten ihr Logo.')) return;
    await saveSettings({ logoId: null }); toast('Logo entfernt'); rerender();
  };
  $('#logo-bon').onchange = async (e) => { await saveSettings({ logoOnBon: e.target.checked }); toast('Gespeichert'); };
  $('#biz').onsubmit = async (e) => {
    e.preventDefault();
    const fd = Object.fromEntries(new FormData(e.target));
    const lines = (x) => x.split('\n').map((l) => l.trim()).filter(Boolean);
    await saveSettings({ ...fd, kleinunternehmer: !!fd.kleinunternehmer, paymentDays: +fd.paymentDays || 14, invoicePrefix: (fd.invoicePrefix || 'RE').trim(),
      expenseCategories: lines(fd.expenseCategories).length ? lines(fd.expenseCategories) : DEFAULT_SETTINGS.expenseCategories,
      incomeCategories: lines(fd.incomeCategories).length ? lines(fd.incomeCategories) : DEFAULT_SETTINGS.incomeCategories });
    toast('Firmendaten gespeichert ✓');
  };
  $('#theme-select').value = Theme.choice;
  $('#theme-select').onchange = (e) => Theme.set(e.target.value);
  $('#dev').onsubmit = async (e) => {
    e.preventDefault();
    const fd = Object.fromEntries(new FormData(e.target));
    await saveDevice({ deviceCode: fd.deviceCode.toUpperCase().trim() || 'A', bonWidth: fd.bonWidth });
    toast('Gespeichert ✓'); rerender();
  };
  $('#year').onchange = (e) => { state.year = +e.target.value; };
  $('#csv').onclick = () => download(`Buchungen_${state.year}.csv`, new Blob(['﻿' + bookingsCSV(state.year)], { type: 'text/csv;charset=utf-8' }));
  $('#zip').onclick = exportZip;
  $('#backup').onclick = exportBackup;
  $('#restore').onclick = () => { $('#import-input').value = ''; $('#import-input').click(); };
  bindOneDrive();
}

/* ======================= Export / Import ======================= */
function download(name, blob) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
const csvCell = (v) => { const s = String(v ?? ''); return /[;"\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
function receiptFileName(r, t, idx) {
  const safe = (x) => String(x || '').replace(/[^\wäöüÄÖÜß-]+/g, '_').slice(0, 40);
  return t ? `${t.date}_${t.type === 'income' ? 'E' : 'A'}_${safe(t.category)}_${fmtNum(t.amount)}EUR_${idx + 1}.${receiptExt(r)}` : `${r.date}_ohne-Buchung_${r.id.slice(0, 6)}.${receiptExt(r)}`;
}
function bookingsCSV(year) {
  const rows = [['Datum', 'Art', 'Kategorie', 'Beschreibung', 'Zahlungsart', 'Einnahme', 'Ausgabe', 'Rechnungsnr.', 'Belege', 'Notiz']];
  const list = yearTx(year).sort((a, b) => a.date.localeCompare(b.date));
  for (const t of list) {
    const inv = t.invoiceId && state.invoices.get(t.invoiceId);
    const recs = receiptsOf(t.id);
    rows.push([fmtDate(t.date), t.type === 'income' ? 'Einnahme' : 'Ausgabe', t.category, t.description, PAYMENT[t.payment] || '',
      t.type === 'income' ? fmtNum(t.amount) : '', t.type === 'expense' ? fmtNum(t.amount) : '', inv?.number || '',
      recs.map((r, i) => receiptFileName(r, t, i)).join(', '), t.note || '']);
  }
  rows.push([]);
  rows.push(['', '', 'Summe Einnahmen', '', '', fmtNum(sumBy(list, 'income'))]);
  rows.push(['', '', 'Summe Ausgaben', '', '', '', fmtNum(sumBy(list, 'expense'))]);
  rows.push(['', '', 'Gewinn', '', '', fmtNum(sumBy(list, 'income') - sumBy(list, 'expense'))]);
  return rows.map((r) => r.map(csvCell).join(';')).join('\r\n');
}

async function exportZip() {
  const y = state.year;
  toast('Steuer-Paket wird erstellt…');
  const files = [{ name: `Buchungen_${y}.csv`, data: new TextEncoder().encode('﻿' + bookingsCSV(y)) }];
  for (const t of yearTx(y)) {
    const recs = receiptsOf(t.id);
    for (let i = 0; i < recs.length; i++) {
      const b = await idbGet('blobs', recs[i].id);
      if (b) files.push({ name: `Belege/${receiptFileName(recs[i], t, i)}`, data: new Uint8Array(await b.arrayBuffer()) });
    }
  }
  for (const r of live('receipts').filter((r) => isUnassigned(r) && r.date.startsWith(String(y)))) {
    const b = await idbGet('blobs', r.id);
    if (b) files.push({ name: `Belege_ohne_Buchung/${receiptFileName(r, null)}`, data: new Uint8Array(await b.arrayBuffer()) });
  }
  const invs = live('invoices').filter((i) => i.date.startsWith(String(y)));
  if (invs.length) {
    const style = await fetch('styles.css').then((r) => r.text()).catch(() => '');
    for (const inv of invs) {
      const html = `<!DOCTYPE html><html lang="de"><meta charset="utf-8"><title>Rechnung ${esc(inv.number)}</title><style>${style}body{padding:24px;background:#fff}</style><body>${invoiceHTML(inv, 'a4')}</body></html>`;
      files.push({ name: `Rechnungen/${inv.number}.html`, data: new TextEncoder().encode(html) });
    }
  }
  download(`Steuer-Paket_${y}.zip`, makeZip(files));
}

/** Minimaler ZIP-Writer (ohne Kompression – JPEGs sind ohnehin komprimiert) */
function makeZip(files) {
  const crcTable = makeZip.t || (makeZip.t = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; }));
  const crc32 = (d) => { let c = 0xffffffff; for (let i = 0; i < d.length; i++) c = crcTable[(c ^ d[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const enc = new TextEncoder(), parts = [], central = [];
  let offset = 0;
  const now = new Date();
  const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  for (const f of files) {
    const name = enc.encode(f.name), crc = crc32(f.data), size = f.data.length;
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
    lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true);
    lh.setUint32(18, size, true); lh.setUint32(22, size, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
    parts.push(lh.buffer, name, f.data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
    ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true); ch.setUint32(20, size, true); ch.setUint32(24, size, true);
    ch.setUint16(28, name.length, true); ch.setUint32(42, offset, true);
    central.push(ch.buffer, name);
    offset += 30 + name.length + size;
  }
  const cdSize = central.reduce((s, p) => s + (p.byteLength ?? p.length), 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
  end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
  return new Blob([...parts, ...central, end.buffer], { type: 'application/zip' });
}

const blobToDataURL = (b) => new Promise((res) => { const r = new FileReader(); r.onload = () => res(r.result); r.readAsDataURL(b); });
async function exportBackup() {
  toast('Backup wird erstellt…');
  const images = {};
  for (const r of live('receipts')) { const b = await idbGet('blobs', r.id); if (b) images[r.id] = await blobToDataURL(b); }
  const data = { app: 'paperless', version: 1, exportedAt: new Date().toISOString(), settings: state.settings,
    transactions: [...state.transactions.values()], invoices: [...state.invoices.values()], receipts: [...state.receipts.values()], images };
  download(`Paperless-Backup_${todayISO()}.json`, new Blob([JSON.stringify(data)], { type: 'application/json' }));
}
async function importBackup(e) {
  const file = e.target.files?.[0]; if (!file) return;
  try {
    const data = JSON.parse(await file.text());
    if (data.app !== 'paperless' && data.app !== 'belegbox') throw new Error('Keine Paperless-Sicherung');
    if (!confirm('Backup einspielen? Vorhandene Daten werden zusammengeführt (neuere Stände gewinnen).')) return;
    for (const [id, url] of Object.entries(data.images || {})) if (!(await idbGet('blobs', id))) await idbPut('blobs', await (await fetch(url)).blob(), id);
    await mergeRemote(data);
    Sync.schedule(); toast('Backup eingespielt ✓'); rerender();
  } catch (err) { alert('Import fehlgeschlagen: ' + err.message); }
}

/** Führt fremde Daten (OneDrive/Backup) mit lokalen zusammen. Gibt true zurück, wenn lokal etwas neuer war. */
async function mergeRemote(remote) {
  let localNewer = false;
  for (const s of STORES) {
    const rmap = new Map((remote[s] || []).map((r) => [r.id, r]));
    for (const [id, r] of rmap) {
      const l = state[s].get(id);
      if (!l || (r.updatedAt || 0) > (l.updatedAt || 0)) await save(s, r, { touch: false });
    }
    for (const [id, l] of state[s]) {
      const r = rmap.get(id);
      if (!r || (l.updatedAt || 0) > (r.updatedAt || 0)) localNewer = true;
    }
  }
  const localLogos = state.settings.logos || {};
  if (remote.settings && (remote.settings.updatedAt || 0) > (state.settings.updatedAt || 0)) {
    state.settings = { ...DEFAULT_SETTINGS, ...remote.settings };
  } else if ((state.settings.updatedAt || 0) > (remote.settings?.updatedAt || 0)) localNewer = true;
  // Logos werden nie gelöscht, sondern immer zusammengeführt (alte Rechnungen verweisen darauf)
  const allLogos = { ...(remote.settings?.logos || {}), ...localLogos, ...(state.settings.logos || {}) };
  if (Object.keys(allLogos).some((k) => !(remote.settings?.logos || {})[k])) localNewer = true;
  state.settings.logos = allLogos;
  await idbPut('kv', state.settings, 'settings');
  return localNewer;
}

/* ======================= OneDrive (Microsoft Graph) ======================= */
const OD = {
  scopes: 'User.Read Files.ReadWrite.AppFolder offline_access',
  get authority() { return `https://login.microsoftonline.com/${state.device.tenant || 'common'}/oauth2/v2.0`; },
  redirectUri: () => location.origin + location.pathname,
  root: '/me/drive/special/approot',
  dataFile: 'paperless-daten.json',
  legacyDataFile: 'belegbox-daten.json', // alter Name, wird beim ersten Sync übernommen
};
const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');

async function odLogin() {
  if (!odClientId()) { toast('Bitte zuerst die Client-ID eintragen.'); return; }
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const st = b64url(crypto.getRandomValues(new Uint8Array(16)));
  localStorage.setItem('od_pkce', JSON.stringify({ verifier, state: st, hash: location.hash }));
  const p = new URLSearchParams({ client_id: odClientId(), response_type: 'code', redirect_uri: OD.redirectUri(), scope: OD.scopes,
    code_challenge: challenge, code_challenge_method: 'S256', state: st, response_mode: 'query', prompt: 'select_account' });
  location.href = `${OD.authority}/authorize?${p}`;
}
async function odHandleRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return;
  const saved = JSON.parse(localStorage.getItem('od_pkce') || '{}');
  localStorage.removeItem('od_pkce');
  history.replaceState(null, '', OD.redirectUri() + (saved.hash || '#/einstellungen'));
  if (q.has('error')) { toast('Anmeldung abgebrochen: ' + (q.get('error_description') || q.get('error')), 6000); return; }
  if (q.get('state') !== saved.state) { toast('Anmeldung fehlgeschlagen (ungültiger Status).'); return; }
  const tok = await odTokenRequest({ grant_type: 'authorization_code', code: q.get('code'), code_verifier: saved.verifier, redirect_uri: OD.redirectUri() });
  if (tok) toast('Mit OneDrive verbunden ✓');
}
async function odTokenRequest(params) {
  const res = await fetch(`${OD.authority}/token`, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: odClientId(), scope: OD.scopes, ...params }) });
  const j = await res.json().catch(() => ({}));
  if (!res.ok) { console.warn('Token-Fehler', j); if (params.grant_type === 'authorization_code') toast('Anmeldung fehlgeschlagen: ' + (j.error_description || res.status), 8000); return null; }
  const auth = { access: j.access_token, refresh: j.refresh_token, expires: Date.now() + (j.expires_in - 120) * 1000 };
  await idbPut('kv', auth, 'auth');
  return auth;
}
async function odToken() {
  const a = await idbGet('kv', 'auth');
  if (!a) return null;
  if (a.expires > Date.now()) return a.access;
  if (!a.refresh) return null;
  const n = await odTokenRequest({ grant_type: 'refresh_token', refresh_token: a.refresh });
  if (!n) { await idbPut('kv', { ...a, expired: true }, 'auth'); return null; }
  return n.access;
}
async function graph(path, opts = {}) {
  const t = await odToken();
  if (!t) { const e = new Error('Nicht angemeldet'); e.auth = true; throw e; }
  return fetch('https://graph.microsoft.com/v1.0' + path, { ...opts, headers: { ...(opts.headers || {}), Authorization: 'Bearer ' + t } });
}
/** Datei hochladen: bis 4 MB direkt, größere Dateien (z. B. PDFs) in Teilen per Upload-Sitzung */
async function odUpload(path, blob, mime) {
  if (blob.size <= 4 * 1024 * 1024) {
    const res = await graph(`${path}:/content`, { method: 'PUT', headers: { 'Content-Type': mime }, body: blob });
    if (!res.ok) throw new Error(`Beleg-Upload fehlgeschlagen (${res.status})`);
    return;
  }
  const s = await graph(`${path}:/createUploadSession`, { method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'replace' } }) });
  if (!s.ok) throw new Error(`Upload-Sitzung fehlgeschlagen (${s.status})`);
  const { uploadUrl } = await s.json();
  const CHUNK = 10 * 327680; // Vielfaches von 320 KiB, wie von OneDrive verlangt
  for (let start = 0; start < blob.size; start += CHUNK) {
    const end = Math.min(start + CHUNK, blob.size);
    // Die Upload-URL ist vorab autorisiert und bekommt keinen Authorization-Header
    const res = await fetch(uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${start}-${end - 1}/${blob.size}` }, body: blob.slice(start, end) });
    if (!res.ok) throw new Error(`Beleg-Upload fehlgeschlagen (${res.status})`);
  }
}
async function odLogout() { await idbDel('kv', 'auth'); await idbDel('kv', 'uploaded'); Sync.status('off'); toast('Von OneDrive abgemeldet'); rerender(); }

const Sync = {
  running: false, again: false, timer: null, last: null, state: 'off', msg: '',
  schedule(ms = 4000) { clearTimeout(this.timer); this.timer = setTimeout(() => this.run(), ms); },
  status(st, msg = '') {
    this.state = st; this.msg = msg;
    const el = $('#sync-indicator');
    el.hidden = st === 'off';
    el.textContent = { ok: '☁️ Synchron', busy: '⟳ Sync…', err: '⚠️ Sync-Fehler', auth: '🔑 Neu anmelden', offline: '📴 Offline' }[st] || '';
    el.title = msg || '';
    const card = $('#od'); if (card) { card.innerHTML = oneDriveCard(); bindOneDrive(); }
  },
  async run() {
    if (!odClientId() || !(await idbGet('kv', 'auth'))) return this.status('off');
    if (!navigator.onLine) return this.status('offline', 'Keine Internetverbindung – Änderungen werden später synchronisiert.');
    if (this.running) { this.again = true; return; }
    this.running = true; this.status('busy');
    try {
      for (let attempt = 0; attempt < 3; attempt++) { if (await this.once()) break; }
      this.last = new Date(); this.status('ok', 'Zuletzt synchronisiert: ' + this.last.toLocaleTimeString('de-DE'));
    } catch (e) {
      console.error(e);
      if (e.auth) this.status('auth', 'Anmeldung abgelaufen – bitte in den Einstellungen neu mit OneDrive verbinden.');
      else this.status('err', e.message);
    } finally {
      this.running = false;
      if (this.again) { this.again = false; this.schedule(500); }
    }
  },
  /** Ein Sync-Durchlauf. Gibt false zurück, wenn die Datei zwischenzeitlich geändert wurde (Retry). */
  async once() {
    // 1. Datenstand aus OneDrive holen
    let remote = {}, etag = null;
    const meta = await graph(`${OD.root}:/${OD.dataFile}`);
    if (meta.ok) {
      const item = await meta.json(); etag = item.eTag;
      remote = await (await fetch(item['@microsoft.graph.downloadUrl'])).json();
    } else if (meta.status === 404) {
      // Noch keine Datei unter neuem Namen: Datenstand aus der alten Datei übernehmen
      const old = await graph(`${OD.root}:/${OD.legacyDataFile}`);
      if (old.ok) remote = await (await fetch((await old.json())['@microsoft.graph.downloadUrl'])).json();
    } else throw new Error(`OneDrive antwortet mit ${meta.status}`);

    // 2. Zusammenführen
    const before = JSON.stringify(remote);
    const hadRemote = meta.ok;
    const localNewer = await mergeRemote(remote);

    // 3. Bilder hoch- bzw. herunterladen
    const uploaded = new Set((await idbGet('kv', 'uploaded')) || []);
    for (const r of state.receipts.values()) {
      const path = `${OD.root}:/belege/${r.id}.${receiptExt(r)}`;
      if (r.deleted) {
        if (uploaded.has(r.id)) { await graph(path, { method: 'DELETE' }); uploaded.delete(r.id); }
        await idbDel('blobs', r.id); urlCache.delete(r.id);
        continue;
      }
      if (uploaded.has(r.id)) continue;
      const blob = await idbGet('blobs', r.id);
      if (blob) {
        await odUpload(path, blob, r.mime || 'image/jpeg');
        uploaded.add(r.id);
      } else {
        const res = await graph(path);
        if (res.ok) {
          const item = await res.json();
          const img = await (await fetch(item['@microsoft.graph.downloadUrl'])).blob();
          await idbPut('blobs', new Blob([img], { type: r.mime || 'image/jpeg' }), r.id); uploaded.add(r.id);
        }
      }
      await idbPut('kv', [...uploaded], 'uploaded');
    }
    await idbPut('kv', [...uploaded], 'uploaded');

    // 4. Zusammengeführten Stand hochladen (nur wenn nötig)
    if (localNewer || !hadRemote) {
      const payload = { app: 'paperless', version: 1, updated: Date.now(), settings: state.settings,
        transactions: [...state.transactions.values()], invoices: [...state.invoices.values()], receipts: [...state.receipts.values()] };
      if (JSON.stringify(payload) !== before) {
        const headers = { 'Content-Type': 'application/json' };
        if (etag) headers['If-Match'] = etag;
        const res = await graph(`${OD.root}:/${OD.dataFile}:/content`, { method: 'PUT', headers, body: JSON.stringify(payload) });
        if (res.status === 412) return false; // anderes Gerät war schneller → neu zusammenführen
        if (!res.ok) throw new Error(`Speichern in OneDrive fehlgeschlagen (${res.status})`);
      }
    }
    if (!location.hash.includes('/neu')) rerenderSoft();
    return true;
  },
};
/** Nach einem Sync die Ansicht aktualisieren, aber nicht während man ein Formular ausfüllt */
function rerenderSoft() {
  const a = document.activeElement;
  if (a && ['INPUT', 'TEXTAREA', 'SELECT'].includes(a.tagName) && view().contains(a)) return;
  if (location.hash.startsWith('#/buchung/') || location.hash.startsWith('#/einstellungen')) return;
  rerender();
}

function oneDriveCard() {
  const d = state.device;
  const connected = Sync.state !== 'off' && Sync.state !== 'auth';
  return `<h3>OneDrive-Synchronisierung</h3>
    <p class="small muted">Alle Buchungen, Rechnungen und Belegfotos werden im Ordner <b>Apps/Paperless</b> deines OneDrive gespeichert und auf allen Geräten abgeglichen, die du mit demselben Microsoft-Konto verbindest.</p>
    ${OD_CLIENT_DEFAULT ? '' : `${!d.clientId ? `<details><summary class="small"><b>Einmalige Einrichtung (ca. 5 Minuten)</b></summary><ol class="small">
      <li>Öffne <a href="https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade" target="_blank" rel="noopener">Microsoft Entra → App-Registrierungen</a> und melde dich mit deinem Microsoft-Konto an.</li>
      <li>„Neue Registrierung“ → Name: <i>Paperless</i> → Kontotypen: <i>Konten in einem beliebigen Organisationsverzeichnis und persönliche Microsoft-Konten</i>.</li>
      <li>Umleitungs-URI: Plattform <b>Single-Page-Anwendung (SPA)</b>, Adresse: <code>${esc(OD.redirectUri())}</code></li>
      <li>„Registrieren“ → die <b>Anwendungs-ID (Client-ID)</b> kopieren und unten einfügen.</li>
    </ol></details>` : ''}
    <label class="field">Client-ID der App-Registrierung<input id="clientId" value="${esc(d.clientId)}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"></label>
    <div class="small muted">Umleitungs-URI: <code>${esc(OD.redirectUri())}</code></div>`}
    <div class="row small"><span>Status:</span><b>${{ off: 'nicht verbunden', ok: 'verbunden ✓', busy: 'synchronisiere…', err: 'Fehler', auth: 'Anmeldung abgelaufen', offline: 'offline' }[Sync.state]}</b><span class="muted">${esc(Sync.msg)}</span></div>
    <div class="btn-row">
      ${connected ? '<button class="btn primary" id="odsync">⟳ Jetzt synchronisieren</button><button class="btn" id="odout">Abmelden</button>'
        : '<button class="btn primary" id="odin">Mit OneDrive verbinden</button>'}
    </div>`;
}
function bindOneDrive() {
  if (!$('#od')) return;
  const ci = $('#clientId');
  if (ci) ci.onchange = async () => { await saveDevice({ clientId: ci.value.trim() }); toast('Client-ID gespeichert'); };
  if ($('#odin')) $('#odin').onclick = async () => { if (ci) await saveDevice({ clientId: ci.value.trim() }); odLogin(); };
  if ($('#odsync')) $('#odsync').onclick = () => Sync.run();
  if ($('#odout')) $('#odout').onclick = odLogout;
}

/* ======================= Design (Hell / Dunkel) ======================= */
const Theme = {
  get choice() { try { return localStorage.getItem('theme') || 'auto'; } catch { return 'auto'; } },
  media: window.matchMedia ? matchMedia('(prefers-color-scheme: dark)') : null,
  resolved() { const c = this.choice; return c === 'auto' ? (this.media?.matches ? 'dark' : 'light') : c; },
  set(choice) { try { localStorage.setItem('theme', choice); } catch {} this.apply(); },
  apply() {
    const t = this.resolved();
    document.documentElement.setAttribute('data-theme', t);
    $('meta[name=theme-color]').setAttribute('content', t === 'dark' ? '#183f32' : '#1f5f4a');
    const btn = $('#theme-toggle');
    btn.textContent = t === 'dark' ? '☀️' : '🌙';
    btn.title = t === 'dark' ? 'Helles Design' : 'Dunkles Design';
    const sel = $('#theme-select'); if (sel) sel.value = this.choice;
  },
  init() {
    this.apply();
    this.media?.addEventListener?.('change', () => this.choice === 'auto' && this.apply());
    $('#theme-toggle').onclick = () => { this.set(this.resolved() === 'dark' ? 'light' : 'dark'); toast(this.resolved() === 'dark' ? 'Dunkles Design' : 'Helles Design', 1200); };
  },
};

/* ======================= Start ======================= */
async function init() {
  Theme.init();
  await loadAll();
  await odHandleRedirect().catch((e) => console.error(e));
  $('#nav-capture').onclick = () => capture('camera');
  $('#camera-input').onchange = onPicked;
  $('#gallery-input').onchange = onPicked;
  $('#import-input').onchange = importBackup;
  $('#lightbox').onclick = () => ($('#lightbox').hidden = true);
  $('#sync-indicator').onclick = () => (Sync.state === 'auth' ? (location.hash = '#/einstellungen') : Sync.run());
  window.addEventListener('hashchange', route);
  window.addEventListener('online', () => Sync.schedule(500));
  window.addEventListener('offline', () => Sync.state !== 'off' && Sync.status('offline'));
  document.addEventListener('visibilitychange', () => document.visibilityState === 'visible' && Sync.schedule(500));
  setInterval(() => document.visibilityState === 'visible' && Sync.run(), 5 * 60 * 1000);
  if (navigator.storage?.persist) navigator.storage.persist();
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
  route();
  Sync.run();
}
init();
