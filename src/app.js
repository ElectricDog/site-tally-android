import { CapacitorHttp, Capacitor, registerPlugin } from '@capacitor/core';
import { FirebaseAuthentication } from '@capacitor-firebase/authentication';
import { FirebaseFirestore } from '@capacitor-firebase/firestore';
import { Geolocation } from '@capacitor/geolocation';
import { Filesystem, Directory, Encoding } from '@capacitor/filesystem';
import { Share } from '@capacitor/share';
import { App } from '@capacitor/app';
import * as XLSX from 'xlsx';

const $ = s => document.querySelector(s);
const app = $('#app'), sheet = $('#sheet'), panel = $('#panel');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const clone = o => JSON.parse(JSON.stringify(o));
const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const NATIVE = Capacitor.isNativePlatform();

const DEF = [
  ['d0', 'Desktop computers', 'Computers'], ['d1', 'Laptops', 'Computers'], ['d2', 'All-in-ones', 'Computers'], ['d3', 'Thin clients', 'Computers'],
  ['b1', 'BCA computers', 'BCA (downtime)'], ['b2', 'BCA keyboards', 'BCA (downtime)'], ['b3', 'BCA printers', 'BCA (downtime)'],
  ['d4', 'Monitors', 'Displays'], ['d5', 'TVs', 'Displays'],
  ['d6', 'Wall mounts', 'Mounting'], ['d7', 'Monitor arms', 'Mounting'], ['d8', 'Carts / WOWs', 'Mounting'],
  ['d9', 'Printers', 'Printing'], ['p1', 'Floor model printers', 'Printing'], ['p2', 'Tabletop printers', 'Printing'], ['d10', 'Label printers', 'Printing'], ['d11', 'Wristband printers', 'Printing'],
  ['d12', 'Docking stations', 'Peripherals'], ['d13', 'Keyboards', 'Peripherals'], ['d14', 'Mice', 'Peripherals'], ['d15', 'Barcode scanners', 'Peripherals'], ['d16', 'Webcams', 'Peripherals'], ['d17', 'Signature pads', 'Peripherals'], ['d18', 'Badge readers', 'Peripherals'],
  ['d19', 'UPS / battery backups', 'Power'], ['d20', 'Network switches', 'Network'], ['d21', 'Access points', 'Network'],
].map(([id, name, group]) => ({ id, name, group }));

const DEF_RULES = [
  { id: 'r1', how: 'contains', text: 'BCA', type: 'BCA', item: 'b1' },
  { id: 'r2', how: 'starts', text: 'E', type: 'Clinical', item: 'd0' },
  { id: 'r3', how: 'starts', text: 'S', type: 'Business', item: 'd0' },
];
const rules = () => master.rules || DEF_RULES;
function classify(name, ids) {
  const N = name.toUpperCase();
  let hit = { type: '', item: 'd0' };
  for (const r of rules()) {
    const t = String(r.text || '').toUpperCase(); if (!t) continue;
    if (r.how === 'contains' ? N.includes(t) : r.how === 'ends' ? N.endsWith(t) : N.startsWith(t)) { hit = { type: r.type || '', item: r.item || 'd0' }; break; }
  }
  if (ids && !ids.has(hit.item)) hit.item = ids.has('d0') ? 'd0' : [...ids][0];
  return hit;
}
const kindCounts = list => { const m = {}; for (const u of list || []) if (u.kind) m[u.kind] = (m[u.kind] || 0) + 1; return m; };
const kindsLine = list => Object.entries(kindCounts(list)).map(([k, n]) => n + ' ' + k.toLowerCase()).join(' · ');

let master = { items: clone(DEF) }, sites = {}, view = 'home', cur = null, q = '', hideZero = false;
let user = null, localOnly = false, mode = 'local', ready = false, shown = '', pendingRender = false, mergeOnSync = false;
const dirty = {}, timers = {}, busy = {}, undo = [];
let listeners = [];
const LS = 'tally.v1';

function saveLocal() { try { localStorage.setItem(LS, JSON.stringify({ master, sites, pend: Object.keys(dirty).filter(k => dirty[k]), hideZero, localOnly, mergeOnSync })); } catch (e) { } }
function loadLocal() {
  try {
    const d = JSON.parse(localStorage.getItem(LS) || 'null'); if (!d) return;
    if (d.master && d.master.items) master = d.master; if (d.sites) sites = d.sites;
    (d.pend || []).forEach(k => dirty[k] = true); hideZero = !!d.hideZero; localOnly = !!d.localOnly; mergeOnSync = !!d.mergeOnSync;
  } catch (e) { }
}

/* ---------- cloud sync (Firestore, per Google account) ---------- */
const base = () => 'users/' + user.uid;
function setMode(m) { mode = m; const el = $('#mode'); if (!el) return; el.textContent = { connecting: 'Connecting…', sync: 'Synced', local: 'On this phone only', error: 'Offline, will sync' }[m] || ''; el.className = m === 'error' ? 'bad' : ''; }
function persist(key) { dirty[key] = true; saveLocal(); clearTimeout(timers[key]); timers[key] = setTimeout(() => flush(key), 450); }
async function flush(key) {
  if (!user || !ready) return;
  if (busy[key]) { clearTimeout(timers[key]); timers[key] = setTimeout(() => flush(key), 300); return; }
  busy[key] = true; dirty[key] = false;
  try {
    if (key === 'master') await FirebaseFirestore.setDocument({ reference: base() + '/app/master', data: clone(master) });
    else {
      const id = key.slice(5);
      if (sites[id]) await FirebaseFirestore.setDocument({ reference: base() + '/sites/' + id, data: clone(sites[id]) });
      else await FirebaseFirestore.deleteDocument({ reference: base() + '/sites/' + id });
    }
    setMode('sync');
  } catch (e) { dirty[key] = true; setMode('error'); clearTimeout(timers[key]); timers[key] = setTimeout(() => flush(key), 8000); }
  busy[key] = false; saveLocal();
}
async function stopSync() { for (const id of listeners) { try { await FirebaseFirestore.removeSnapshotListener({ callbackId: id }); } catch (e) { } } listeners = []; ready = false; }
async function startSync() {
  await stopSync(); setMode('connecting');
  let gotM = false, gotS = false;
  const fromCloud = new Set(); let masterMap = {};
  const done = () => {
    if (!(gotM && gotS) || ready) return;
    ready = true; setMode('sync');
    if (mergeOnSync) { mergeOnSync = false; for (const id of Object.keys(sites)) if (!fromCloud.has(id)) dirty['site:' + id] = true; saveLocal(); }
    Object.keys(dirty).forEach(k => { if (dirty[k]) flush(k); });
  };
  listeners.push(await FirebaseFirestore.addDocumentSnapshotListener({ reference: base() + '/app/master' }, (ev, err) => {
    if (err || !ev) { setMode('error'); return; }
    const s = ev.snapshot, fc = s.metadata && s.metadata.fromCache;
    if (s.data && mergeOnSync && !gotM) {
      // First sync after signing in: the account's list wins, and this phone's own additions are added to it.
      const merged = mergeMaster(s.data, master);
      master = merged.master; dirty.master = merged.added; masterMap = merged.map; for (const x of Object.values(sites)) remap(x, masterMap);
      if (migrateMaster()) dirty.master = true;
      saveLocal(); render();
    } else if (s.data && !dirty.master && !busy.master) { master = { items: s.data.items || [], ...(s.data.rules ? { rules: s.data.rules } : {}), ...(s.data.presets ? { presets: s.data.presets } : {}), ...(s.data.mig ? { mig: s.data.mig } : {}) }; if (migrateMaster()) persist('master'); saveLocal(); render(); }
    if (!s.data && !fc && !gotM) dirty.master = true; // first time: upload this phone's list
    if (!fc || s.data) { gotM = true; done(); }
  }));
  listeners.push(await FirebaseFirestore.addCollectionSnapshotListener({ reference: base() + '/sites' }, (ev, err) => {
    if (err || !ev) { setMode('error'); return; }
    const seen = new Set();
    for (const s of ev.snapshots) { if (!s.data) continue; const id = s.data.id || s.id; seen.add(id); const k = 'site:' + id; const mine = sites[id];
      if (mergeOnSync ? (!mine || (s.data.updated || 0) >= (mine.updated || 0)) : (!dirty[k] && !busy[k])) { putSite(id, s.data); if (mergeOnSync) { dirty[k] = false; fromCloud.add(id); } } else if (mergeOnSync && mine) fillIn(mine, fix(clone(s.data))); }
    const fc = ev.snapshots.some(s => s.metadata && s.metadata.fromCache);
    if (!fc && !mergeOnSync) for (const id of Object.keys(sites)) if (!seen.has(id) && !dirty['site:' + id] && !busy['site:' + id]) delete sites[id];
    if (!fc) { gotS = true; done(); }
    if (view === 'site' && !sites[cur]) view = 'home';
    saveLocal(); render();
  }));
  setTimeout(() => { if (!ready) setMode('error'); }, 12000);
}

/* ---------- backups and merging ---------- */
function mergeMaster(main, other) {
  const m = clone(main); m.items = m.items || []; let added = false;
  const map = {}, byName = new Map(m.items.map(i => [String(i.name).toLowerCase(), i.id])), mainIds = new Set(m.items.map(i => i.id));
  for (const i of (other && other.items) || []) if (i && i.id && !mainIds.has(i.id)) { const to = byName.get(String(i.name).toLowerCase()); if (to) map[i.id] = to; }
  const ids = new Set(m.items.map(i => i.id)), names = new Set(m.items.map(i => String(i.name).toLowerCase()));
  for (const i of (other && other.items) || []) if (i && i.id && i.name && !ids.has(i.id) && !names.has(String(i.name).toLowerCase())) { m.items.push(i); ids.add(i.id); names.add(String(i.name).toLowerCase()); added = true; }
  const have = new Set((m.presets || []).map(p => p.id)), extra = ((other && other.presets) || []).filter(p => p && p.id && p.items && !have.has(p.id));
  if (extra.length) { m.presets = [...(m.presets || []), ...extra]; added = true; }
  if (!m.rules && other && other.rules) { m.rules = other.rules; added = true; }
  return { master: m, added, map };
}
/* Points a site's data at item ids that changed when two master lists were joined. */
function remap(s, map) {
  fix(s); let hit = false;
  for (const [from, to] of Object.entries(map)) {
    for (const f of ['counts', 'targets', 'inotes']) if (s[f][from] != null) { if (s[f][to] == null) s[f][to] = s[f][from]; delete s[f][from]; hit = true; }
    if (s.units[from]) { s.units[to] = [...(s.units[to] || []), ...s.units[from]]; delete s.units[from]; hit = true; }
    for (const u of Object.values(s.units).flat()) if (u && u.per && u.per[from] != null) { u.per = { ...u.per }; if (u.per[to] == null) u.per[to] = u.per[from]; delete u.per[from]; hit = true; }
  }
  return hit;
}
/* Finds the site a backup or spreadsheet belongs to: same id, same computers, or same name. */
function findSame(s) {
  if (s.id && sites[s.id]) return sites[s.id];
  const hosts = x => new Set(Object.values(x.units || {}).flat().map(u => u.host).filter(Boolean)), mine = hosts(s);
  const all = Object.values(sites);
  return all.find(o => { const h = [...hosts(o)]; const n = h.filter(x => mine.has(x)).length; return n && n >= Math.min(h.length, mine.size) / 2; })
    || all.find(o => s.name && String(o.name).trim().toLowerCase() === String(s.name).trim().toLowerCase());
}
/* Turns a spreadsheet exported by Site Tally back into sites. */
function readExcel(buf) {
  const wb = XLSX.read(buf, { type: 'array' }), out = { master: { items: [] }, sites: {} };
  const str = v => v == null ? '' : String(v).trim(), items = new Map(); let raw = [];
  const itemId = (name, group) => { const k = name.toLowerCase(); if (!items.has(k)) { const m = findMaster(name), it = { id: m ? m.id : uid() + items.size, name, group: group || 'Other' }; items.set(k, it); if (!m) out.master.items.push(it); } return items.get(k).id; };
  const META = { 'department / area': 'place', address: 'addr', city: 'city', county: 'county', state: 'state', zip: 'zip', phone: 'phone', 'ticket / project': 'ticket', contact: 'contact', date: 'date', notes: 'notes' };
  const COL = { 'asset tag': 'tag', serial: 'sn', 'computer name': 'host', 'printer name': 'host', 'device name': 'host', 'ip address': 'ip', brand: 'brand', model: 'model', 'operating system': 'os', memory: 'ram', storage: 'disk', 'screen size': 'size', connection: 'conn', 'toner / label type': 'supply', 'battery date': 'batt', condition: 'cond', monitors: 'monOut', 'connected printers': 'prnOut', peripherals: 'perOut', 'room / location': 'room', 'port / connected to': 'port', 'mac address': 'mac', 'terminal id': 'tid', note: 'note', type: 'kind' };
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' }).map(r => r.map(str));
    if (!rows.length || rows[0][0] !== 'Site' || !rows[0][1] || (rows[1] || [])[0] !== 'Department / area') continue;
    const s = fix({ name: rows[0][1], done: false }), xs = new Map(); let part = 'meta', cols = [];
    const idOf = (name, group) => { const k = name.toLowerCase(); if (xs.has(k)) return xs.get(k); if (/^only at/i.test(group || '')) { const x = { id: uid() + 'x' + xs.size, name }; s.extra.push(x); xs.set(k, x.id); return x.id; } return itemId(name, group); };
    for (const r of rows.slice(1)) {
      const a = r[0];
      if (!r.some(Boolean)) { if (part !== 'meta') part = 'none'; continue; }
      if (a === 'Item' && r[1] === 'Group') { part = 'items'; continue; }
      if (a === 'Logged by type') { part = 'skip'; continue; }
      if (a === 'Logged units') { part = 'units0'; continue; }
      if (part === 'units0') { raw = r; cols = r.map(h => h.toLowerCase()); part = 'units'; continue; }
      if (part === 'meta') { const k = META[a.toLowerCase()]; if (k) s[k] = r[1]; else if (a === 'Status') s.done = r[1] === 'Done'; continue; }
      if (part === 'items') {
        if (a === 'Total' && !r[1]) { part = 'none'; continue; }
        const id = idOf(a, r[1]), c = parseInt(r[2]) || 0, t = parseInt(r[3]) || 0;
        if (c) s.counts[id] = c; if (t) s.targets[id] = t; if (r[5]) s.inotes[id] = r[5];
      }
      if (part === 'units') {
        const u = {}; let when = 0; cols.forEach((h, k) => { if (COL[h]) u[COL[h]] = r[k] || ''; else if (h === 'logged') when = Date.parse(r[k]) || 0; else if (h && r[k] && !RESERVED.has(h)) (u.cf = u.cf || {})[raw[k]] = r[k]; });
        const id = idOf(a), list = s.units[id] = s.units[id] || [], sig = JSON.stringify([s.name, a, u, list.length]);
        let h = 0; for (const ch of sig) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
        list.push({ id: 'xl' + h.toString(36), ...u, t: when || Date.now() });
      }
    }
    out.sites['xl' + Object.keys(out.sites).length] = s;
  }
  // Layout with one tab per category
  const bySite = new Map(), exIds = new Map();
  const siteOf = n => { if (!bySite.has(n)) { const s = fix({ name: n, done: false }); bySite.set(n, s); out.sites['xl' + Object.keys(out.sites).length] = s; } return bySite.get(n); };
  const sheets = wb.SheetNames.map(n => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' }).map(r => r.map(str)));
  for (const rows of sheets) {
    if (!rows.length || rows[0][0] !== 'Category' || !rows[0][1]) continue;
    const g = rows[0][1]; let part = '', cols = [];
    const idFor = (s, n) => { if (g !== EXTRA_GROUP) return itemId(n, g); const k = s.name + '|' + n.toLowerCase(); if (!exIds.has(k)) { const x = { id: uid() + 'x' + exIds.size, name: n }; s.extra.push(x); exIds.set(k, x.id); } return exIds.get(k); };
    for (const r of rows.slice(1)) {
      if (!r.some(Boolean)) { part = ''; continue; }
      if (r[0] === 'Site' && r[1] === 'Item') { raw = r; cols = r.map(h => h.toLowerCase()); part = cols[2] === 'count' ? 'items' : 'units'; continue; }
      if (!part || !r[0] || !r[1]) continue;
      const s = siteOf(r[0]), id = idFor(s, r[1]);
      if (part === 'items') { const c = parseInt(r[2]) || 0, t = parseInt(r[3]) || 0; if (c) s.counts[id] = c; if (t) s.targets[id] = t; if (r[5]) s.inotes[id] = r[5]; }
      else {
        const u = {}; let when = 0; cols.forEach((h, k) => { if (COL[h]) u[COL[h]] = r[k] || ''; else if (h === 'logged') when = Date.parse(r[k]) || 0; else if (h && r[k] && !RESERVED.has(h)) (u.cf = u.cf || {})[raw[k]] = r[k]; });
        const list = s.units[id] = s.units[id] || []; let h = 0; for (const ch of JSON.stringify([s.name, r[1], u, list.length])) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
        list.push({ id: 'xl' + h.toString(36), ...u, t: when || Date.now() });
      }
    }
  }
  if (bySite.size) for (const rows of sheets) if (rows.length && rows[0][0] === 'Site' && rows[0][1] === 'Department / area') for (const r of rows.slice(1)) { const s = bySite.get(r[0]); if (s) rows[0].forEach((h, k) => { const f = META[h.toLowerCase()]; if (f) s[f] = r[k]; else if (h === 'Status') s.done = r[k] === 'Done'; }); }
  // Turn "Monitors" and "Connected printers" text back into data and links
  for (const s of Object.values(out.sites)) {
    const names = new Map(); for (const i of items.values()) if (isPrinter(i)) for (const u of s.units[i.id] || []) names.set(unitLabel(u, i.name).toLowerCase(), u.id);
    for (const x of s.extra) if (isPrinter(x)) for (const u of s.units[x.id] || []) names.set(unitLabel(u, x.name).toLowerCase(), u.id);
    for (const u of Object.values(s.units).flat()) {
      if (u.monOut) u.mons = u.monOut === 'None' ? 0 : parseInt(u.monOut) || '';
      if (u.prnOut) {
        const l = u.prnOut.split(';').map(x => x.trim()).filter(Boolean), other = []; u.printers = [];
        for (let n of l) {
          let id = names.get(n.toLowerCase()), d = false;
          if (!id && l.length > 1 && /_D$/.test(n)) { d = true; n = n.slice(0, -2); id = names.get(n.toLowerCase()); }
          if (id) u.printers.push(id); else other.push(n);
          if (d) u.defPrn = id || 'other:' + n;
        }
        u.prnOther = other.join('; ');
      }
      if (u.perOut) { u.per = {}; for (const x of u.perOut.split(';')) { const m = x.trim().match(/^(\d+)\s*[×x]\s*(.+)$/); if (!m) continue; const e = s.extra.find(y => y.name.toLowerCase() === m[2].toLowerCase()); u.per[e ? e.id : itemId(m[2], 'Peripherals')] = +m[1]; } }
      delete u.monOut; delete u.prnOut; delete u.perOut;
    }
  }
  return Object.keys(out.sites).length ? { data: out, cut: false, excel: true } : null;
}
/* Reads a backup. If it was cut off part-way, keeps everything up to the last complete entry. */
function readBackup(text) {
  let t = String(text || ''); const a = t.indexOf('{'); if (a < 0) return null;
  t = t.slice(a).trim();
  try { return { data: JSON.parse(t), cut: false }; } catch (e) { }
  const stack = []; let inS = false, es = false, best = null;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (inS) { if (es) es = false; else if (c === '\\') es = true; else if (c === '"') inS = false; continue; }
    if (c === '"') inS = true;
    else if (c === '{') stack.push('}');
    else if (c === '[') stack.push(']');
    else if (c === '}' || c === ']') { if (stack.pop() !== c) break; best = [i + 1, stack.slice()]; if (!stack.length) break; }
    else if (c === ',') best = [i, stack.slice()];
  }
  if (!best) return null;
  try { return { data: JSON.parse(t.slice(0, best[0]) + best[1].reverse().join('')), cut: best[1].length > 0 }; } catch (e) { return null; }
}
/* Adds whatever site s has that site old is missing. Never changes what old already has. */
function fillIn(old, s) {
  let unitsN = 0;
  fix(old);
  const xm = {};
  for (const x of s.extra) { const y = old.extra.find(y => y.id !== x.id && String(y.name).toLowerCase() === String(x.name).toLowerCase()); if (y) xm[x.id] = y.id; }
  remap(s, xm); s.extra = s.extra.filter(x => !xm[x.id]);
  const known = new Map(); for (const u of Object.values(old.units).flat()) for (const v of [u.id, u.host, u.tag, u.sn]) if (v && !known.has(v)) known.set(v, u.id);
  const moved = {}, fresh = [];
  // Units with no name, tag or serial are matched on what they say, so importing twice doesn't double them.
  const sig = (k, u) => u.host || u.tag || u.sn ? '' : JSON.stringify([k, ...Object.keys(u).filter(f => !['id', 't', 'printers', 'defPrn'].includes(f) && u[f] && (typeof u[f] !== 'object' || Object.values(u[f]).some(Boolean))).sort().map(f => [f, u[f]])]);
  const blank = new Map(), sameIds = new Set(Object.values(s.units).flat().map(u => u && u.id)); for (const [k, l] of Object.entries(old.units)) for (const u of l) { const g = sig(k, u); if (g && !sameIds.has(u.id)) blank.set(g, [...(blank.get(g) || []), u.id]); }
  for (const [k, list] of Object.entries(s.units)) for (const u of list || []) if (u && u.id) {
    const key = [u.id, u.host, u.tag, u.sn].find(v => v && known.has(v));
    if (key) { moved[u.id] = known.get(key); continue; }
    const g = sig(k, u), twin = g && blank.get(g); if (twin && twin.length) { moved[u.id] = twin.shift(); continue; }
    (old.units[k] = old.units[k] || []).push(u); fresh.push(u); unitsN++;
  }
  for (const u of fresh) if (u.printers) { u.printers = u.printers.map(x => moved[x] || x); if (moved[u.defPrn]) u.defPrn = moved[u.defPrn]; }
  for (const f of ['counts', 'targets', 'inotes']) for (const [k, v] of Object.entries(s[f])) if (old[f][k] == null) old[f][k] = v;
  for (const x of s.extra) if (!old.extra.some(y => y.id === x.id)) old.extra.push(x);
  for (const [k, v] of Object.entries(s)) if (old[k] == null || old[k] === '') old[k] = v;
  if (/^Recovered site/.test(old.name) && s.name) old.name = s.name;
  return unitsN;
}
/* Adds a backup's sites without ever replacing newer or fuller data. */
function importBackup(d, cut) {
  let sitesN = 0, unitsN = 0; const mm = mergeMaster(master, d.master);
  master = mm.master;
  for (const raw of Object.values(d.sites || {})) {
    if (!raw || typeof raw !== 'object') continue;
    const s = fix(clone(raw)), whole = !!(s.id && s.name);
    remap(s, mm.map);
    const same = findSame(s); if (same) s.id = same.id; else if (!s.id) { const k = Object.keys(d.sites).find(k => d.sites[k] === raw); s.id = /^xl\d+$/.test(k) ? uid() : k; }
    const old = sites[s.id];
    if (old && whole && !cut && (s.updated || 0) > (old.updated || 0)) sites[s.id] = s;
    else if (old) {
      unitsN += fillIn(old, s);
      if (old.updated) old.updated = Date.now();
    } else {
      if (!s.name) s.name = 'Recovered site' + (s.city ? ' (' + s.city + ')' : '');
      if (!s.created) s.created = Date.now();
      s.done = !!s.done; sites[s.id] = s; unitsN += unitsOf(s);
    }
    persist('site:' + s.id); sitesN++;
  }
  persist('master');
  return { sitesN, unitsN };
}
async function shareBackup() {
  try {
    const w = await Filesystem.writeFile({ path: `Site Tally backup - ${today()}.json`, data: JSON.stringify({ app: 'site-tally', master, sites }), directory: Directory.Cache, encoding: Encoding.UTF8 });
    await Share.share({ title: 'Site Tally backup', files: [w.uri], dialogTitle: 'Save or send backup' });
  } catch (e) { if (!/cancel/i.test(String(e && e.message))) toast('Backup failed: ' + (e && e.message || e)); }
}

/* ---------- auth ---------- */
async function signIn() {
  try {
    const r = await FirebaseAuthentication.signInWithGoogle();
    user = r.user; if (!user) return toast('Sign-in was cancelled');
    if (localOnly || Object.keys(sites).length) mergeOnSync = true;
    localOnly = false; saveLocal(); view = 'home'; shown = ''; render(true); startSync();
  } catch (e) { toast('Google sign-in failed: ' + (e && e.message || e)); }
}
async function signOut() {
  await stopSync(); try { await FirebaseAuthentication.signOut(); } catch (e) { }
  user = null; sites = {}; master = { items: clone(DEF) }; Object.keys(dirty).forEach(k => delete dirty[k]); localOnly = false; saveLocal(); view = 'login'; shown = ''; render(true);
}

/* ---------- helpers ---------- */
const fix = s => { for (const k of ['counts', 'targets', 'inotes', 'units']) s[k] = s[k] || {}; s.extra = s.extra || []; return s; };
const itemsFor = s => [...master.items.map(i => ({ ...i, x: 0 })), ...s.extra.map(i => ({ ...i, group: 'Only at this site', x: 1 }))];
const totalOf = s => itemsFor(fix(s)).reduce((a, i) => a + (s.counts[i.id] || 0), 0);
const unitsOf = s => Object.values(s.units || {}).reduce((a, u) => a + u.length, 0);
const cityLine = s => [s.city, s.state].filter(Boolean).join(', ');
/* Replaces a site's data without breaking a screen that already has it open. */
function putSite(id, data) {
  const x = sites[id]; if (!x) { sites[id] = data; return; }
  if (x === data) return; for (const k of Object.keys(x)) delete x[k]; Object.assign(x, data); fix(x);
}
function mut(s, fn, msg) { undo.push({ id: s.id, data: clone(s) }); if (undo.length > 40) undo.shift(); fn(); s.updated = Date.now(); persist('site:' + s.id); if (msg) toast(msg, true); if (!sheet.hidden) setTimeout(() => { if (!sheet.hidden) render(); }, 0); }
let tt;
function toast(msg, canUndo) { $('#tmsg').textContent = msg; $('#tundo').hidden = !canUndo; $('#toast').hidden = false; clearTimeout(tt); tt = setTimeout(() => $('#toast').hidden = true, 4500); }
$('#tundo').onclick = () => { const u = undo.pop(); if (!u) return; putSite(u.id, u.data); persist('site:' + u.id); $('#toast').hidden = true; render(true); if (!sheet.hidden && redraw) redraw(); };

/* ---------- views ---------- */
function render(force) {
  const ae = document.activeElement;
  if (!force && ae && ae.id !== 'q' && app.contains(ae) && ae.matches('input,textarea,select')) { pendingRender = true; return; }
  const key = view + ':' + cur;
  if (shown !== key) { shown = key; q = ''; shell(); }
  fill(); setMode(mode);
}
app.addEventListener('focusout', () => { if (pendingRender) { pendingRender = false; setTimeout(render, 0); } });

const WEB = false;
let sheetItem = null;
/* ---------- look: icons and category colours ---------- */
const svg = d => `<svg class="i" viewBox="0 0 24 24" aria-hidden="true">${d.split('|').map(p => p[0] === 'c' ? `<circle cx="${p.split(',')[1]}" cy="${p.split(',')[2]}" r="${p.split(',')[3]}"/>` : `<path d="${p}"/>`).join('')}</svg>`;
const IC = {
  plus: 'M12 5v14|M5 12h14', back: 'M15 5l-7 7 7 7', dots: 'c,5,12,1.2|c,12,12,1.2|c,19,12,1.2', find: 'c,11,11,6.5|M16 16l4.5 4.5',
  list: 'M9 6h11|M9 12h11|M9 18h11|M4 6h.5|M4 12h.5|M4 18h.5', sheet: 'M5 4h14v16H5z|M5 9h14|M5 14.500h14|M11 9v11', order: 'M6 3h12v18l-3-2-3 2-3-2-3 2z|M9 8h6|M9 12h6', extra: 'M12 4l2.300 5 5.200.600-3.900 3.600 1.100 5.300L12 15.800 7.300 18.500l1.100-5.300L4.500 9.600 9.700 9z', copy: 'M9 9h11v11H9z|M5 15H4V4h11v1', tally: 'M5 5v14|M9.500 5v14|M14 5v14|M18.500 5v14|M3 16L21 8',
};
const CATS = [
  [/bca|downtime/i, 352, 'M12 4l9 16H3z|M12 10v4.500|M12 17.300v.200'],
  [/only at/i, 24, IC.extra],
  [/computer|laptop|pc/i, 216, 'M5 5h14v10H5z|M2.500 19h19|M9 15v4|M15 15v4'],
  [/display|monitor|tv/i, 190, 'M3 5h18v11H3z|M12 16v4|M8 20h8'],
  [/mount|cart/i, 32, 'M5 4v16|M5 8h7l4 4|M5 14h5l6-2|c,18,12,2'],
  [/print/i, 262, 'M7 9V4h10v5|M7 17H4V9h16v8h-3|M7 14h10v6H7z'],
  [/peripheral|accessor/i, 322, 'M3 7h18v10H3z|M7 10.500h.200|M11 10.500h.200|M15 10.500h.200|M8 14h8'],
  [/power|batter/i, 46, 'M13 3L5 13.500h6L10 21l8.500-11H12.500z'],
  [/network/i, 168, 'c,12,5,2|c,5,19,2|c,19,19,2|M12 7v5|M5 17v-3h14v3'],
  [/cable/i, 100, 'M8 3v5|M16 3v5|M6 8h12v3a6 6 0 0 1-12 0z|M12 17v4'],
  [/pay|card/i, 144, 'M3 6h18v12H3z|M3 10h18|M7 14.500h3'],
  [/phone|mobile/i, 8, 'M8 3h8v18H8z|M11.500 18h1'],
  [/av|audio|video|conference/i, 286, 'M3 7h11v10H3z|M14 11l6-3v8l-6-3'],
];
const catOf = g => { const c = CATS.find(([re]) => re.test(g || '')); if (c) return { h: c[1], d: c[2] }; let h = 0; for (const x of String(g)) h = (h * 31 + x.charCodeAt(0)) % 360; return { h, d: 'M4 8l8-4 8 4v8l-8 4-8-4z|M4 8l8 4 8-4|M12 12v8' }; };
const catIcon = g => { const c = catOf(g); return `<span class="ic" style="--h:${c.h}">${svg(c.d)}</span>`; };
const groupTotals = s => { const m = new Map(); for (const i of itemsFor(s)) { const g = i.group || 'Other', c = s.counts[i.id] || 0; m.set(g, (m.get(g) || 0) + c); } return m; };
const mixBar = s => `<div class="mix" aria-hidden="true">${[...groupTotals(s)].filter(x => x[1]).map(([g, n]) => `<i style="--h:${catOf(g).h};flex:${n}"></i>`).join('')}</div>`;
const dockBtn = (a, icon, label, pri) => `<button data-a="${a}"${pri ? ' class="pri"' : ''}>${svg(IC[icon])}<span>${label}</span></button>`;
const findBox = label => `<div class="find">${svg(IC.find)}<input id="q" type="search" placeholder="${label}" aria-label="${label}"></div>`;

function shell() {
  if (view === 'login') {
    app.innerHTML = `<div class="login"><div class="logo">${svg(IC.tally)}</div><h1>Site Tally</h1><p class="hint">Count equipment at every site. Sign in with Google to sync your sites and master list between devices.</p>
    <button class="btn pri" data-a="signin">Sign in with Google</button><button class="btn" data-a="localonly">Use without signing in</button></div>`;
    return;
  }
  const back = `<button class="ib" data-a="go-home" aria-label="Back to sites">${svg(IC.back)}</button>`;
  if (view === 'home') app.innerHTML = `<div class="top big1"><h1>Site Tally</h1><span id="mode"></span>${WEB ? '' : `<button class="ib" data-a="home-menu" aria-label="Menu">${svg(IC.dots)}</button>`}</div>
  <div id="upd"></div><div class="tools">${findBox('Search sites')}</div><p class="hint" id="hsum" style="margin:0 2px 10px"></p><div id="list" class="cards"></div>
  <nav class="dock">${dockBtn('new-site', 'plus', 'New site', 1)}${dockBtn('go-master', 'list', 'Master list')}${dockBtn('export-all', 'sheet', 'Excel')}${WEB ? dockBtn('backup', 'copy', 'Backup') : ''}</nav>`;
  else if (view === 'site') app.innerHTML = `<div class="top">${back}<h1 id="sname"></h1><button class="ib" data-a="site-menu" aria-label="Site options">${svg(IC.dots)}</button></div>
  <div id="smeta" class="hint" style="margin:0 2px 10px"></div><div class="sum" id="sum"></div>
  <div class="tools">${findBox('Find an item')}<button class="btn tg" data-a="toggle-zero" id="hz">Hide zeros</button></div>
  <div class="cats" id="cats"></div><div id="list" class="secs"></div>
  <nav class="dock">${dockBtn('order', 'order', 'Import order')}${dockBtn('add-extra', 'extra', 'Site extra')}${dockBtn('add-master', 'plus', 'New item')}${dockBtn('export-site', 'sheet', 'Excel')}</nav><span id="mode" hidden></span>`;
  else app.innerHTML = `<div class="top">${back}<h1>Master list</h1><span id="mode"></span></div>
  <div class="msplit"><section><p class="hint" style="margin-top:0">These items show up in every site. Rename, regroup or reorder them here; counts already taken stay with their sites.</p>
  <div class="bar"><button class="btn pri" data-a="presets">Add from presets</button><button class="btn" data-a="preset-new">Make a preset</button></div>
  <form class="addrow" id="mform"><input id="mname" placeholder="New item" aria-label="New item name" required><input id="mgroup" placeholder="Group" list="groups" aria-label="Group" style="max-width:34%"><button class="btn pri">Add</button></form>
  <datalist id="groups"></datalist><div id="list" class="list"></div></section>
  <section><h2>Computer name rules</h2>
  <p class="hint" style="margin-top:4px">When you paste computer names into a site, each name is checked against these rules from top to bottom. The first match sets its type and which item it counts under. Names that match nothing go under Desktop computers.</p>
  <div id="rules" class="list"></div><div class="bar" style="margin-top:10px"><button class="btn" data-a="r-add">+ Add rule</button></div></section></div>`;
  const qi = $('#q'); if (qi) qi.oninput = () => { q = qi.value.trim().toLowerCase(); fill(); };
}

function fill() {
  const L = $('#list'); if (!L) return;
  if (view === 'home') {
    $('#upd').innerHTML = updateInfo ? `<button class="upd" data-a="update"><b>Update available: build ${updateInfo.n}</b><span>${esc((updateInfo.notes.split('\n')[0] || 'Tap to install').slice(0, 90))}</span></button>` : '';
    const every = Object.values(sites).map(fix), all = every.reduce((a, s) => a + totalOf(s), 0);
    $('#hsum').textContent = every.length ? `${every.length} site${every.length === 1 ? '' : 's'}, ${all} item${all === 1 ? '' : 's'} counted` : '';
    const arr = every.filter(s => !q || [s.name, s.place, s.ticket, s.addr, s.city].join(' ').toLowerCase().includes(q)).sort((a, b) => (a.done - b.done) || (b.updated || 0) - (a.updated || 0));
    L.innerHTML = arr.length ? arr.map(s => `<button class="card" data-a="open-site" data-id="${esc(s.id)}"><h2><span>${esc(s.name)}${s.done ? '<span class="chip">Done</span>' : ''}</span><b>${totalOf(s)}</b></h2><p>${[s.place, cityLine(s), s.ticket && ('#' + s.ticket), s.date].filter(Boolean).map(esc).join(' · ') || 'No details yet'}${unitsOf(s) ? ' · ' + unitsOf(s) + ' logged' : ''}</p>${mixBar(s)}</button>`).join('') : `<div class="empty" style="grid-column:1/-1">${q ? 'No sites match that search.' : 'No sites yet. Tap “New site” to start a tally for a hospital, building or floor.'}</div>`;
  } else if (view === 'site') {
    const s = sites[cur]; if (!s) { view = 'home'; return render(true); } fix(s);
    $('#sname').textContent = s.name;
    $('#smeta').textContent = [s.place, [s.addr, cityLine(s), s.zip].filter(Boolean).join(', '), s.ticket && ('Ticket ' + s.ticket), s.date, s.done && 'Marked done'].filter(Boolean).join(' · ');
    const items = itemsFor(s), tot = totalOf(s), kinds = items.filter(i => s.counts[i.id]).length;
    $('#sum').innerHTML = `<div><b>${tot}</b><span>counted</span></div><div><b>${kinds}</b><span>kinds of item</span></div><div><b>${unitsOf(s)}</b><span>logged</span></div>${tot ? mixBar(s) : ''}`;
    $('#hz').setAttribute('aria-pressed', hideZero);
    const groups = [], by = {}, tg = groupTotals(s);
    for (const i of items) { const c = s.counts[i.id] || 0; if (q && !i.name.toLowerCase().includes(q)) continue; if (hideZero && !c) continue; const g = i.group || 'Other'; if (!by[g]) { by[g] = []; groups.push(g); } by[g].push(i); }
    const bar = $('#cats'), x = bar.scrollLeft; bar.hidden = groups.length < 2;
    bar.innerHTML = groups.map(g => { const c = catOf(g); return `<button data-a="to-cat" data-g="${esc(g)}" style="--h:${c.h}">${svg(c.d)}${esc(g)}${tg.get(g) ? ` <b>${tg.get(g)}</b>` : ''}</button>`; }).join(''); bar.scrollLeft = x;
    L.innerHTML = groups.length ? groups.map(g => `<section class="sec" data-grp="${esc(g)}"><div class="grp">${catIcon(g)}<span>${esc(g)}</span><b>${tg.get(g) || 0}</b></div><div class="list">${by[g].map(i => rowHTML(s, i)).join('')}</div></section>`).join('') : `<div class="empty">${q || hideZero ? 'Nothing to show with this filter.' : 'Your master list is empty. Add items to start tallying.'}</div>`;
  } else if (view === 'master') {
    const gs = [...new Set(master.items.map(i => i.group).filter(Boolean))];
    $('#groups').innerHTML = gs.map(g => `<option value="${esc(g)}">`).join('');
    L.innerHTML = master.items.length ? master.items.map(i => `<div class="mrow" data-id="${esc(i.id)}"><input class="mn" value="${esc(i.name)}" aria-label="Item name"><button class="del" data-a="m-del" aria-label="Delete item">✕</button><input class="mg" value="${esc(i.group || '')}" list="groups" placeholder="Group" aria-label="Group"><button data-a="m-up" aria-label="Move up">↑</button><button data-a="m-down" aria-label="Move down">↓</button></div>`).join('') : '<div class="empty">No items yet. Add your first one above.</div>';
    const opts = master.items.map(i => `<option value="${esc(i.id)}">${esc(i.name)}</option>`).join('');
    $('#rules').innerHTML = rules().map(r => `<div class="rrow" data-r="${esc(r.id)}"><select class="rh" aria-label="Match">${[['starts', 'Starts with'], ['contains', 'Contains'], ['ends', 'Ends with']].map(([v, l]) => `<option value="${v}"${r.how === v ? ' selected' : ''}>${l}</option>`).join('')}</select><input class="rt" value="${esc(r.text)}" placeholder="Text, e.g. E" aria-label="Text to match"><input class="ry" value="${esc(r.type)}" placeholder="Type, e.g. Clinical" aria-label="Type"><select class="ri" aria-label="Count under">${opts.replace(`value="${esc(r.item)}"`, `value="${esc(r.item)}" selected`)}</select><button data-a="r-up" aria-label="Move rule up">↑ Move up</button><button class="del" data-a="r-del">Delete rule</button></div>`).join('') || '<div class="empty">No rules. Pasted names all go under Desktop computers.</div>';
    $('#mform').onsubmit = e => { e.preventDefault(); const n = $('#mname').value.trim(); if (!n) return; master.items.push({ id: uid(), name: n, group: $('#mgroup').value.trim() || 'Other' }); persist('master'); $('#mname').value = ''; fill(); $('#mname').focus(); };
  }
}
function rowHTML(s, i) {
  const c = s.counts[i.id] || 0, t = s.targets[i.id], u = (s.units[i.id] || []).length, n = s.inotes[i.id];
  const kl = kindsLine(s.units[i.id]), ml = modelsLine(s.units[i.id]);
  const meta = [t ? `<span class="${c >= t ? 'met' : ''}">${c} of ${t}</span>` : '', esc(kl) || (u ? u + ' logged' : ''), u && c > u ? (c - u) + ' blank' : '', esc(ml), n ? 'has note' : ''].filter(Boolean).join(' · ');
  return `<div class="row${c ? ' on' : ''}${sheetItem === i.id ? ' sel' : ''}" data-id="${esc(i.id)}"><button class="nm" data-a="item">${esc(i.name)}${meta ? `<small>${meta}</small>` : ''}${t ? `<span class="goal${c >= t ? ' met' : ''}"><i style="width:${Math.min(100, c / t * 100)}%"></i></span>` : ''}</button><div class="step"><button class="st" data-a="dec" aria-label="Remove one ${esc(i.name)}">−</button><output class="ct">${c}</output><button class="st pl" data-a="inc" aria-label="Add one ${esc(i.name)}">+</button></div></div>`;
}

/* ---------- main actions ---------- */
app.addEventListener('click', e => {
  const b = e.target.closest('[data-a]'); if (!b) return;
  const a = b.dataset.a, row = b.closest('[data-id]'), id = row && row.dataset.id;
  const s = cur && sites[cur];
  if (a === 'item' && id === sheetItem && !sheet.hidden) return;
  if (!sheet.hidden && !/^(inc|dec|to-cat|toggle-zero|m-|r-)/.test(a)) { if (!canLeave()) return; if (/^(go-|open-site)/.test(a)) hideSheet(); }
  if (a === 'to-cat') { const t = [...app.querySelectorAll('[data-grp]')].find(x => x.dataset.grp === b.dataset.g); if (t) t.scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion:reduce)').matches ? 'auto' : 'smooth' }); return; }
  switch (a) {
    case 'signin': return signIn();
    case 'localonly': localOnly = true; saveLocal(); view = 'home'; setMode('local'); return render(true);
    case 'home-menu': return homeMenu();
    case 'update': return updateSheet();
    case 'new-site': return siteForm();
    case 'open-site': cur = id; view = 'site'; return render(true);
    case 'go-home': view = 'home'; cur = null; return render(true);
    case 'go-master': view = 'master'; return render(true);
    case 'export-all': return exportSheet(Object.keys(sites));
    case 'export-site': return exportSheet([cur]);
    case 'site-menu': return siteMenu();
    case 'toggle-zero': hideZero = !hideZero; saveLocal(); return fill();
    case 'add-extra': return addItemForm(true);
    case 'add-master': return addItemForm(false);
    case 'inc': case 'dec': {
      const d = a === 'inc' ? 1 : -1, c = s.counts[id] || 0; if (d < 0 && !c) return;
      mut(s, () => { s.counts[id] = c + d; if (!s.counts[id]) delete s.counts[id]; });
      try { navigator.vibrate && navigator.vibrate(12); } catch (_) { }
      if (sheetItem === id && !sheet.hidden) redrawKeep(s);
      return fill();
    }
    case 'item': return itemSheet(id);
    case 'paste': return pasteSheet();
    case 'order': return orderSheet();
    case 'presets': return presetsSheet();
    case 'preset-new': return presetEditor(false);
    case 'r-add': master.rules = [...clone(rules()), { id: uid(), how: 'starts', text: '', type: '', item: 'd0' }]; persist('master'); fill(); { const r = app.querySelectorAll('.rrow .rt'); r[r.length - 1].focus(); } return;
    case 'r-del': case 'r-up': {
      const rid = b.closest('[data-r]').dataset.r, rs = clone(rules()), k = rs.findIndex(r => r.id === rid);
      if (a === 'r-del') rs.splice(k, 1); else if (k > 0) [rs[k - 1], rs[k]] = [rs[k], rs[k - 1]];
      master.rules = rs; persist('master'); return fill();
    }
    case 'm-up': case 'm-down': { const k = master.items.findIndex(i => i.id === id), j = k + (a === 'm-up' ? -1 : 1); if (j < 0 || j >= master.items.length) return;[master.items[k], master.items[j]] = [master.items[j], master.items[k]]; persist('master'); return fill(); }
    case 'm-del': b.dataset.a = 'm-del-yes'; b.textContent = 'Sure?'; setTimeout(() => { if (b.isConnected) { b.dataset.a = 'm-del'; b.textContent = '✕'; } }, 3000); return;
    case 'm-del-yes': { const it = master.items.find(i => i.id === id); master.items = master.items.filter(i => i.id !== id); persist('master'); toast(`Removed “${it.name}” from the master list`); return fill(); }
  }
});
app.addEventListener('change', e => {
  const rr = e.target.closest('.rrow');
  if (rr) {
    const rs = clone(rules()), r = rs.find(x => x.id === rr.dataset.r); if (!r) return;
    const t = e.target.classList;
    if (t.contains('rh')) r.how = e.target.value; if (t.contains('rt')) r.text = e.target.value.trim(); if (t.contains('ry')) r.type = e.target.value.trim(); if (t.contains('ri')) r.item = e.target.value;
    master.rules = rs; persist('master'); return;
  }
  const r = e.target.closest('.mrow'); if (!r) return; const it = master.items.find(i => i.id === r.dataset.id); if (!it) return;
  if (e.target.classList.contains('mn')) { const v = e.target.value.trim(); if (v) it.name = v; else e.target.value = it.name; }
  if (e.target.classList.contains('mg')) it.group = e.target.value.trim() || 'Other';
  persist('master');
});

/* ---------- sheets ---------- */
let redraw = null, warned = 0;
/* On a wide (unfolded) screen the panel sits beside the list, so both stay usable at once. */
function openSheet(draw) { sheetItem = null; redraw = draw; draw(); sheet.hidden = false; panel.scrollTop = 0; document.body.classList.add('open'); }
function hideSheet() { presetPick = ''; sheetItem = null; sheet.hidden = true; document.body.classList.remove('open'); redraw = null; panel.innerHTML = ''; panel.onclick = panel.onchange = null; }
function closeSheet() { hideSheet(); render(true); }
/* Asks for a second tap before throwing away typed info. */
function canLeave() {
  if (sheet.hidden || Date.now() - warned < 5000) return true;
  if (![...panel.querySelectorAll('#uf input:not([type=checkbox]),#sf input,#sf textarea')].some(e => e.value !== e.defaultValue)) return true;
  warned = Date.now(); toast('You typed something that isn’t saved. Tap again to leave it.'); return false;
}
sheet.addEventListener('click', e => { if (e.target.closest('.scrim')) { if (canLeave()) closeSheet(); } else if (e.target.closest('[data-close]')) closeSheet(); });
const head = (t, i) => { return `<div class="sh">${i ? catIcon(i.group) : ''}<h2>${esc(t)}</h2><button class="x" data-close aria-label="Close">×</button></div>`; };

function homeMenu() {
  openSheet(() => {
    panel.innerHTML = head('Menu') + `<p class="hint" style="margin-top:0">${user ? 'Signed in as ' + esc(user.email || user.displayName) + '. Sites sync to your Google account.' : 'Not signed in. Everything is saved on this phone only.'}</p><div class="menu">
    ${user ? '<button data-s="out">Sign out</button>' : '<button data-s="in">Sign in with Google to sync</button>'}
    <button data-s="import">Import a backup or Excel file</button>
    <button data-s="backup">Save a backup file</button>
    <button data-s="upd">Check for updates (you have build ${myBuild || '?'})</button></div>`;
  });
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    switch (b.dataset.s) {
      case 'out': closeSheet(); return signOut();
      case 'in': closeSheet(); return signIn();
      case 'backup': return shareBackup();
      case 'import': return importSheet();
      case 'upd': closeSheet(); return checkUpdate(true);
    }
  };
}
function importSheet() {
  let found = null, txt = '';
  openSheet(() => {
    if (found) {
      const list = Object.values(found.data.sites || {}), units = list.reduce((a, s) => a + unitsOf(s || {}), 0);
      panel.innerHTML = head('Import backup') + (found.cut ? `<p style="margin:0 0 10px"><b>This backup is cut off.</b> The end is missing, so only the part before the cut can be brought back. If your sites are saved to your Google account, sign in first instead.</p>` : '') +
        `<p class="hint">Found ${list.length} site${list.length === 1 ? '' : 's'}, ${units} logged unit${units === 1 ? '' : 's'} and ${((found.data.master || {}).items || []).length} master list items. Nothing you already have is deleted or replaced by older data.</p>
        <div class="bar"><button class="btn pri" data-s="ok">${found.cut ? 'Import what’s there' : 'Import'}</button><button class="btn" data-s="back">Back</button></div>`;
      return;
    }
    panel.innerHTML = head('Import backup') + `<p class="hint" style="margin-top:0">Pick an Excel file or backup file saved from Site Tally, or paste the text from the web version’s “Copy backup” button.</p>
    <label class="btn pri filebtn">Choose an Excel or backup file<input type="file" id="impf" hidden></label>
    <label>Or paste the backup text<textarea id="imp" rows="7">${esc(txt)}</textarea></label><button class="btn" data-s="go" style="width:100%;margin-top:10px">Read pasted text</button>`;
  });
  const read = t => {
    let r = null; try { r = typeof t === 'string' ? readBackup(t) : readExcel(t); } catch (e) { }
    if (!r || !r.data || !(r.data.sites || (r.data.master && r.data.master.items))) return toast('That doesn’t look like a Site Tally backup or Excel export');
    found = r; redraw();
  };
  panel.onchange = async e => { if (e.target.id !== 'impf' || !e.target.files[0]) return;
    const buf = new Uint8Array(await e.target.files[0].arrayBuffer());
    read(buf[0] === 0x50 && buf[1] === 0x4B ? buf : new TextDecoder().decode(buf)); };
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    if (b.dataset.s === 'go') { txt = $('#imp').value; return read(txt); }
    if (b.dataset.s === 'back') { found = null; return redraw(); }
    if (b.dataset.s === 'ok') { const r = importBackup(found.data, found.cut); closeSheet(); toast(`Imported ${r.sitesN} site${r.sitesN === 1 ? '' : 's'}`); }
  };
}

/* ---------- address lookup (OpenStreetMap) ---------- */
const UA = { 'User-Agent': 'SiteTally/1.0 (personal equipment tally app)', 'Accept-Language': 'en' };
async function osm(path) {
  const r = await CapacitorHttp.get({ url: 'https://nominatim.openstreetmap.org/' + path, headers: UA });
  if (r.status !== 200) throw new Error('Lookup failed (' + r.status + ')');
  return typeof r.data === 'string' ? JSON.parse(r.data) : r.data;
}
function parsePlace(p) {
  const a = p.address || {}, x = p.extratags || {};
  return {
    pname: p.name || a.amenity || a.building || a.office || '',
    addr: [a.house_number, a.road].filter(Boolean).join(' '),
    city: a.city || a.town || a.village || a.hamlet || a.suburb || '',
    county: a.county || '', state: a.state || '', zip: a.postcode || '',
    phone: x.phone || x['contact:phone'] || '', website: x.website || x['contact:website'] || '',
    lat: p.lat, lon: p.lon, label: p.display_name || '',
  };
}

function siteForm(edit) {
  const s = edit ? sites[cur] : { date: today() };
  const f = Object.assign({}, s);
  let results = null, busyLook = false;
  const field = (k, label, extra = '') => `<label>${label}<input id="f_${k}" value="${esc(f[k])}" ${extra}></label>`;
  const grab = () => { for (const el of panel.querySelectorAll('input[id^=f_],textarea[id^=f_]')) f[el.id.slice(2)] = el.value.trim(); };
  openSheet(() => {
    panel.innerHTML = head(edit ? 'Site details' : 'New site') + `<form id="sf">
    ${field('name', 'Site name', 'required placeholder="e.g. Mercy General, 4th floor"')}
    <label>Address or place<input id="f_addr" value="${esc(f.addr)}" placeholder="Type an address or hospital name"></label>
    <div class="bar"><button type="button" class="btn" data-s="look">${busyLook ? 'Looking up…' : 'Look up address'}</button><button type="button" class="btn" data-s="here">Use my location</button></div>
    ${results ? (results.length ? `<div class="geo">${results.map((r, i) => `<button type="button" data-s="pick" data-i="${i}"><b>${esc(r.pname || r.addr || r.city)}</b><span>${esc(r.label)}</span></button>`).join('')}</div>` : '<p class="hint">No matches. Try adding the city or ZIP.</p>') : ''}
    <div class="two">${field('city', 'City')}${field('county', 'County')}${field('state', 'State')}${field('zip', 'ZIP', 'inputmode="numeric"')}</div>
    <div class="two">${field('place', 'Department / area', 'placeholder="e.g. ICU"')}${field('ticket', 'Ticket / project #')}</div>
    <div class="two">${field('contact', 'On-site contact')}${field('phone', 'Phone', 'inputmode="tel"')}</div>
    <div class="two">${field('date', 'Date', 'type="date"')}${field('website', 'Website')}</div>
    <label>Site notes<textarea id="f_notes" rows="3" placeholder="Parking, who to check in with, loading dock…">${esc(f.notes)}</textarea></label>
    ${edit ? '' : presetSelect()}<button class="btn pri" style="width:100%;margin-top:8px">${edit ? 'Save' : 'Create and start tallying'}</button></form>`;
    $('#sf').onsubmit = e => {
      e.preventDefault(); grab(); if (!f.name) return $('#f_name').focus();
      const keys = ['name', 'addr', 'city', 'county', 'state', 'zip', 'place', 'ticket', 'contact', 'phone', 'date', 'website', 'notes', 'lat', 'lon'];
      const data = {}; for (const k of keys) data[k] = f[k] || '';
      if (edit) mut(s, () => Object.assign(s, data));
      else { const id = uid(); sites[id] = fix({ id, ...data, done: false, created: Date.now(), updated: Date.now() }); persist('site:' + id); cur = id; view = 'site'; if (presetPick) { const pp = allPresets().find(x => x.id === presetPick); if (pp) toast(applyPreset(sites[id], pp, true, true)); } }
      closeSheet();
    };
  });
  panel.onclick = async e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    if (b.dataset.s === 'look') {
      grab(); if (!f.addr) return toast('Type an address or place name first');
      busyLook = true; redraw();
      try { results = (await osm('search?format=jsonv2&addressdetails=1&extratags=1&namedetails=1&countrycodes=us&limit=6&q=' + encodeURIComponent(f.addr))).map(parsePlace); }
      catch (err) { toast('Address lookup failed. Check your signal.'); }
      busyLook = false; redraw();
    }
    if (b.dataset.s === 'here') {
      grab(); toast('Finding your location…');
      try {
        const p = await Geolocation.getCurrentPosition({ enableHighAccuracy: true, timeout: 15000 });
        const r = parsePlace(await osm(`reverse?format=jsonv2&addressdetails=1&extratags=1&zoom=18&lat=${p.coords.latitude}&lon=${p.coords.longitude}`));
        results = [r]; redraw();
      } catch (err) { toast('Could not get your location. Check location permission.'); }
    }
    if (b.dataset.s === 'pick') {
      grab(); const r = results[+b.dataset.i];
      for (const k of ['city', 'county', 'state', 'zip', 'phone', 'website']) if (r[k]) f[k] = r[k];
      if (r.addr) f.addr = r.addr; f.lat = r.lat; f.lon = r.lon;
      if (!f.name && r.pname) f.name = r.pname;
      results = null; redraw(); toast('Filled in from OpenStreetMap');
    }
  };
}

function siteMenu() {
  const s = sites[cur]; let confirm = false;
  const q2 = encodeURIComponent([s.name, s.addr, s.city, s.state, s.zip].filter(Boolean).join(', '));
  const maps = s.lat ? `https://www.google.com/maps/dir/?api=1&destination=${s.lat},${s.lon}` : `https://www.google.com/maps/search/?api=1&query=${q2}`;
  openSheet(() => {
    panel.innerHTML = head(s.name) + `<div class="menu">
    <button data-s="edit">Edit site details</button>
    ${s.addr || s.lat ? `<a href="${esc(maps)}">Directions in Maps</a>` : ''}
    ${s.phone ? `<a href="tel:${esc(s.phone.replace(/[^\d+]/g, ''))}">Call ${esc(s.phone)}</a>` : ''}
    <button data-s="order">Import a purchase order</button>
    <button data-s="preset">Apply a preset (adds items and targets)</button>
    <button data-s="savepreset">Save this site as a preset</button>
    <button data-s="dup">Duplicate as a new site (same extras and targets, counts at zero)</button>
    <button data-s="done">${s.done ? 'Reopen this site' : 'Mark this site done'}</button>
    <button data-s="text">Share tally as text</button>
    <button data-s="xl">Export this site to Excel</button>
    <button data-s="del" class="warn">${confirm ? 'Tap again to delete this site for good' : 'Delete site'}</button></div>`;
  });
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    switch (b.dataset.s) {
      case 'edit': return siteForm(true);
      case 'order': return orderSheet();
      case 'preset': return applyPresetSheet();
      case 'savepreset': return presetEditor(true);
      case 'dup': { const id = uid(), n = fix(clone(s)); Object.assign(n, { id, name: s.name + ' (copy)', counts: {}, units: {}, inotes: {}, done: false, date: today(), created: Date.now(), updated: Date.now() }); sites[id] = n; persist('site:' + id); cur = id; closeSheet(); return toast('Duplicated. You are now in the copy.'); }
      case 'done': mut(s, () => s.done = !s.done, s.done ? 'Reopened' : 'Marked done'); return closeSheet();
      case 'text': return Share.share({ title: s.name, text: textOf(s) }).catch(() => { });
      case 'xl': closeSheet(); return exportSheet([cur]);
      case 'del': if (!confirm) { confirm = true; return redraw(); }
        undo.push({ id: s.id, data: clone(s) }); delete sites[s.id]; persist('site:' + s.id); view = 'home'; cur = null; closeSheet(); return toast('Site deleted', true);
    }
  };
}
function textOf(s) {
  fix(s); const L = [s.name, [s.place, s.addr, cityLine(s), s.ticket && 'Ticket ' + s.ticket, s.date].filter(Boolean).join(' · '), ''];
  for (const i of itemsFor(s)) { const c = s.counts[i.id] || 0, t = s.targets[i.id]; if (c || t) { const kc = Object.entries(kindCounts(s.units[i.id])).map(([k, n]) => n + ' ' + k).join(', '); L.push(`${i.name}: ${c}${t ? ' of ' + t : ''}${kc ? ' (' + kc + ')' : ''}`); } }
  L.push('', 'Total: ' + totalOf(s)); return L.join('\n');
}

function addItemForm(extra) {
  const s = sites[cur];
  openSheet(() => {
    panel.innerHTML = head(extra ? 'Extra item for this site' : 'Add to master list') + `<p class="hint" style="margin-top:0">${extra ? 'Only shows up at ' + esc(s.name) + '. Good for one-off or niche gear.' : 'Shows up in every site, now and later.'}</p><form id="af"><label>Item name<input id="a_n" required placeholder="${extra ? 'e.g. Vocera badges' : 'e.g. Projectors'}"></label>${extra ? '' : `<label>Group<input id="a_g" list="ag" placeholder="e.g. Displays"></label><datalist id="ag">${[...new Set(master.items.map(i => i.group))].map(g => `<option value="${esc(g)}">`).join('')}</datalist>`}<button class="btn pri" style="width:100%;margin-top:8px">Add</button></form>`;
    $('#af').onsubmit = e => {
      e.preventDefault(); const n = $('#a_n').value.trim(); if (!n) return;
      if (extra) mut(s, () => s.extra.push({ id: uid(), name: n }));
      else { master.items.push({ id: uid(), name: n, group: $('#a_g').value.trim() || 'Other' }); persist('master'); }
      closeSheet(); toast(`Added “${n}”`);
    };
  });
}


/* ---------- presets ---------- */
const PRESETS = [
  { id: 'p-std', name: 'My standard order items', items: [['Monitors', 'Displays'], ['Desktop computers', 'Computers'], ['VESA mounts', 'Mounting'], ['Badge readers', 'Peripherals'], ['Docking stations', 'Peripherals'], ['USB hubs', 'Peripherals'], ['Headsets', 'Peripherals'], ['Webcams', 'Peripherals'], ['Dictation microphones', 'Peripherals'], ['Signature pads', 'Peripherals'], ['Barcode scanners', 'Peripherals'], ['Document scanners', 'Peripherals'], ['Keyboards', 'Peripherals'], ['Label printers', 'Printing'], ['Label rolls', 'Printing'], ['Printers', 'Printing'], ['Scanner holders', 'Mounting'], ['Tech box cradles', 'Mounting'], ['Wall arms', 'Mounting'], ['Wall tracks', 'Mounting'], ['Arm work surfaces', 'Mounting'], ['Credit card readers', 'Payments'], ['Card reader stands', 'Payments'], ['UPS / battery backups', 'Power'], ['Surge protectors', 'Power'], ['HDMI cables', 'Cables'], ['DisplayPort to HDMI adapters', 'Cables'], ['Power cables', 'Cables'], ['Power extension cords', 'Cables'], ['USB extension cables', 'Cables'], ['USB A-B cables', 'Cables'], ['Cat 6 patch cables', 'Cables'], ['Cable ties / velcro', 'Cables']] },
  { id: 'p-nurse', name: 'Nurse station', items: [['Desktop computers', 'Computers'], ['Monitors', 'Displays'], ['Keyboards', 'Peripherals'], ['Mice', 'Peripherals'], ['Printers', 'Printing'], ['Label printers', 'Printing'], ['Wristband printers', 'Printing'], ['Barcode scanners', 'Peripherals'], ['Badge readers', 'Peripherals'], ['Desk phones', 'Phones']] },
  { id: 'p-clin', name: 'Clinical workstation / exam room', items: [['Desktop computers', 'Computers'], ['Thin clients', 'Computers'], ['Monitors', 'Displays'], ['Wall mounts', 'Mounting'], ['Monitor arms', 'Mounting'], ['Keyboards', 'Peripherals'], ['Mice', 'Peripherals'], ['Barcode scanners', 'Peripherals'], ['Badge readers', 'Peripherals'], ['Signature pads', 'Peripherals']] },
  { id: 'p-bca', name: 'BCA downtime kit', items: [['BCA computers', 'BCA (downtime)'], ['BCA keyboards', 'BCA (downtime)'], ['BCA mice', 'BCA (downtime)'], ['BCA monitors', 'BCA (downtime)'], ['BCA printers', 'BCA (downtime)'], ['UPS / battery backups', 'Power']] },
  { id: 'p-print', name: 'Printing', items: [['Printers', 'Printing'], ['Floor model printers', 'Printing'], ['Tabletop printers', 'Printing'], ['Label printers', 'Printing'], ['Wristband printers', 'Printing'], ['Specimen label printers', 'Printing'], ['Prescription printers', 'Printing'], ['Toner / supplies', 'Printing']] },
  { id: 'p-wow', name: 'Carts / WOWs', items: [['Carts / WOWs', 'Mounting'], ['Laptops', 'Computers'], ['Cart batteries', 'Power'], ['Barcode scanners', 'Peripherals'], ['Keyboards', 'Peripherals'], ['Mice', 'Peripherals']] },
  { id: 'p-net', name: 'Network closet', items: [['Network switches', 'Network'], ['Access points', 'Network'], ['Patch panels', 'Network'], ['Routers / firewalls', 'Network'], ['UPS / battery backups', 'Power'], ['Network cables', 'Cables']] },
  { id: 'p-av', name: 'Conference room / AV', items: [['TVs', 'Displays'], ['Projectors', 'Displays'], ['Wall mounts', 'Mounting'], ['Conference cameras', 'AV'], ['Speakerphones', 'AV'], ['Mini PCs', 'Computers'], ['HDMI cables / adapters', 'Cables']] },
  { id: 'p-phone', name: 'Phones & mobile devices', items: [['Desk phones', 'Phones'], ['Cordless phones', 'Phones'], ['Mobile devices (Zebra, iPhone)', 'Phones'], ['Vocera badges', 'Phones'], ['Charging stations', 'Power']] },
  { id: 'p-acc', name: 'Cables & accessories', items: [['Power cords', 'Cables'], ['Network cables', 'Cables'], ['DisplayPort cables', 'Cables'], ['HDMI cables / adapters', 'Cables'], ['USB hubs', 'Peripherals'], ['Docking stations', 'Peripherals'], ['Headsets', 'Peripherals'], ['Webcams', 'Peripherals'], ['Privacy screens', 'Displays'], ['Surge protectors', 'Power']] },
];
const allPresets = () => [
  ...(master.presets || []).map(p => ({ ...p, mine: true })),
  ...PRESETS.map(p => ({ ...p, items: p.items.map(([name, group]) => ({ name, group })) })),
];
const findMaster = n => master.items.find(i => i.name.toLowerCase() === String(n).toLowerCase());
let presetPick = '';
const presetSelect = () => `<label>Start from a preset (optional)<select id="f_preset"><option value="">None</option>${allPresets().map(p => `<option value="${esc(p.id)}"${presetPick === p.id ? ' selected' : ''}>${esc(p.name)}</option>`).join('')}</select></label>`;

function applyPreset(s, p, toMaster, setT) {
  fix(s); let added = 0, targets = 0, mAdded = false;
  mut(s, () => {
    for (const i of p.items) {
      let m = findMaster(i.name) || s.extra.find(x => x.name.toLowerCase() === i.name.toLowerCase());
      if (!m) {
        m = { id: uid(), name: i.name };
        if (toMaster) { m.group = i.group || 'Other'; master.items.push(m); mAdded = true; } else s.extra.push(m);
        added++;
      }
      if (setT && i.target) { s.targets[m.id] = i.target; targets++; }
    }
  });
  if (mAdded) persist('master');
  return `Applied “${p.name}”` + (added ? ` · ${added} item${added === 1 ? '' : 's'} added` : '') + (targets ? ` · ${targets} target${targets === 1 ? '' : 's'} set` : '');
}

function presetsSheet() {
  let open = null, sel = {};
  openSheet(() => {
    const ps = allPresets();
    panel.innerHTML = head('Presets') + `<p class="hint" style="margin-top:0">Tap a preset to see its items, untick anything you don't want, then add them to your master list. Items already on your list are skipped.</p>
    <div class="menu">${ps.map(p => {
      const have = p.items.filter(i => findMaster(i.name)).length;
      return `<button data-s="open" data-p="${esc(p.id)}">${esc(p.name)}${p.mine ? '<span class="chip">Mine</span>' : ''}<small class="pmeta">${p.items.length} items${have ? ' · ' + have + ' already on your list' : ''}</small></button>` +
        (open === p.id ? `<div class="pitems">${p.items.map((i, k) => { const h = !!findMaster(i.name); return `<label class="ck"><input type="checkbox" data-k="${k}"${h ? ' disabled checked' : sel[k] === false ? '' : ' checked'}> <span>${esc(i.name)} <small>${esc(i.group || '')}${i.target ? ' · target ' + i.target : ''}${h ? ' · already on list' : ''}</small></span></label>`; }).join('')}
        <div class="bar"><button class="btn pri" data-s="add">Add to master list</button>${p.mine ? '<button class="btn" data-s="del" style="color:var(--ac)">Delete preset</button>' : ''}</div></div>` : '');
    }).join('')}</div>
    <div class="bar"><button class="btn" data-s="new">+ Make my own preset</button></div>`;
  });
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    const p = allPresets().find(x => x.id === open);
    switch (b.dataset.s) {
      case 'open': open = open === b.dataset.p ? null : b.dataset.p; sel = {}; return redraw();
      case 'add': {
        let n = 0;
        p.items.forEach((i, k) => { if (sel[k] === false || findMaster(i.name)) return; master.items.push({ id: uid(), name: i.name, group: i.group || 'Other' }); n++; });
        if (n) persist('master'); toast(n ? `Added ${n} item${n === 1 ? '' : 's'} to the master list` : 'Nothing new to add'); return redraw();
      }
      case 'del': master.presets = (master.presets || []).filter(x => x.id !== open); open = null; persist('master'); toast('Preset deleted'); return redraw();
      case 'new': return presetEditor(false);
    }
  };
  panel.onchange = e => { const k = e.target.dataset.k; if (k != null) sel[k] = e.target.checked; };
}

function presetEditor(fromSite) {
  const s = fromSite && fix(sites[cur]);
  const cands = fromSite
    ? itemsFor(s).filter(i => s.counts[i.id] || s.targets[i.id]).map(i => ({ name: i.name, group: i.x ? 'Other' : i.group, target: s.targets[i.id] || s.counts[i.id] || '' }))
    : master.items.map(i => ({ name: i.name, group: i.group, target: '' }));
  const on = cands.map(() => !!fromSite), tg = cands.map(c => c.target);
  openSheet(() => {
    panel.innerHTML = head(fromSite ? 'Save site as a preset' : 'Make a preset') + `<p class="hint" style="margin-top:0">${fromSite ? 'Saves the items counted at this site. Counts become target numbers, so the next site set up from this preset shows how many to expect.' : 'Tick the items this preset should include. Targets are optional: they show “3 of 5” style progress when you apply the preset to a site.'}</p>
    <label>Preset name<input id="pn" placeholder="e.g. Typical ICU room" value="${esc(fromSite ? s.name : '')}"></label>
    ${cands.length ? `<div class="pitems" style="background:none;padding:0">${cands.map((c, k) => `<div class="prow"><label class="ck"><input type="checkbox" data-k="${k}"${on[k] ? ' checked' : ''}> <span>${esc(c.name)} <small>${esc(c.group || '')}</small></span></label><input type="number" inputmode="numeric" min="0" data-t="${k}" value="${esc(tg[k])}" placeholder="Target" aria-label="Target for ${esc(c.name)}"></div>`).join('')}</div>` : '<p class="empty">Nothing counted at this site yet.</p>'}
    <button class="btn pri" data-s="save" style="width:100%;margin-top:12px">Save preset</button>`;
  });
  panel.onchange = e => { const t = e.target; if (t.dataset.k != null) on[t.dataset.k] = t.checked; if (t.dataset.t != null) tg[t.dataset.t] = t.value; };
  panel.onclick = e => {
    if (!e.target.closest('[data-s=save]')) return;
    const name = $('#pn').value.trim(); if (!name) { toast('Give the preset a name'); return $('#pn').focus(); }
    const items = cands.map((c, k) => ({ name: c.name, group: c.group || 'Other', ...(parseInt(tg[k]) > 0 ? { target: parseInt(tg[k]) } : {}) })).filter((_, k) => on[k]);
    if (!items.length) return toast('Tick at least one item');
    master.presets = [...(master.presets || []), { id: uid(), name, items }]; persist('master');
    closeSheet(); toast(`Saved preset “${name}”`);
  };
}

function applyPresetSheet() {
  const s = fix(sites[cur]); let toM = true, setT = true;
  openSheet(() => {
    panel.innerHTML = head('Apply a preset') + `<p class="hint" style="margin-top:0">Adds the preset's items to ${esc(s.name)} and sets their target counts. Your existing counts aren't changed.</p>
    <label class="ck"><input type="checkbox" id="ptm"${toM ? ' checked' : ''}> Add missing items to the master list (untick to add them to this site only)</label>
    <label class="ck"><input type="checkbox" id="pst"${setT ? ' checked' : ''}> Set target counts from the preset</label>
    <div class="menu" style="margin-top:8px">${allPresets().map(p => `<button data-s="ap" data-p="${esc(p.id)}">${esc(p.name)}${p.mine ? '<span class="chip">Mine</span>' : ''}<small class="pmeta">${p.items.length} items${p.items.some(i => i.target) ? ' · has targets' : ''}</small></button>`).join('')}</div>`;
  });
  panel.onchange = e => { if (e.target.id === 'ptm') toM = e.target.checked; if (e.target.id === 'pst') setT = e.target.checked; };
  panel.onclick = e => {
    const b = e.target.closest('[data-s=ap]'); if (!b) return;
    const p = allPresets().find(x => x.id === b.dataset.p); if (!p) return;
    const msg = applyPreset(s, p, toM, setT); closeSheet(); toast(msg, true);
  };
}

panel.addEventListener('change', e => { if (e.target.id === 'f_preset') presetPick = e.target.value; });


/* ---------- computers: paste names, item sheet ---------- */
const isComputer = i => i && (i.group === 'Computers' || /computer|laptop|all-in-one|thin client|desktop|workstation/i.test(i.name));
const NAME_RE = /^[A-Za-z]{0,8}\d{3,}[A-Za-z0-9-]*$/;
function parseNames(text) {
  const out = [];
  for (const line of String(text).split(/\r?\n/)) {
    const toks = line.trim().split(/[\s,;]+/).filter(Boolean); if (!toks.length) continue;
    if (toks.every(t => NAME_RE.test(t))) toks.forEach(t => out.push({ name: t.toUpperCase(), room: '' }));
    else out.push({ name: toks[0].toUpperCase(), room: line.trim().slice(line.trim().indexOf(toks[0]) + toks[0].length).replace(/^[\s,;:\-–]+/, '').trim() });
  }
  return out;
}

function pasteSheet(fixed, text0) {
  const s = fix(sites[cur]); let rows = null, txt = text0 || '', room = '', plus = true, mons = '', useBlank = true;
  const nameOf = id => (itemsFor(s).find(i => i.id === id) || {}).name || 'Unknown item';
  const back = () => fixed ? itemSheet(fixed) : closeSheet();
  const build = () => {
    const seen = new Set(), have = new Set(), ids = new Set(itemsFor(s).map(i => i.id));
    for (const list of Object.values(s.units)) for (const u of list) { if (u.host) have.add(u.host.toUpperCase()); if (u.tag) have.add(u.tag.toUpperCase()); }
    rows = [];
    for (const p of parseNames(txt)) {
      if (seen.has(p.name)) continue; seen.add(p.name);
      const c = classify(p.name, ids);
      rows.push({ ...p, type: c.type, item: fixed || c.item, dup: have.has(p.name) });
    }
    if (!rows.length) { rows = null; toast('Paste at least one computer name'); }
  };
  if (txt) build();
  openSheet(() => {
    if (!rows) {
      panel.innerHTML = head('Paste computer names') + `<p class="hint" style="margin-top:0">One per line, or separated by spaces or commas. Each name is saved as both the computer name and the asset tag. To add a room, put it after the name on the same line, like “E263311301 Room 12”.</p>
      <textarea id="pt" rows="9" placeholder="S263311301&#10;E263311301 Room 12" autocapitalize="characters">${esc(txt)}</textarea>
      <div class="bar"><button class="btn pri" data-s="prev">Preview</button>${fixed ? '<button class="btn" data-s="back">Back</button>' : ''}</div>`;
      return;
    }
    const ok = rows.filter(r => !r.dup), by = {};
    for (const r of ok) { const k = (r.type || 'No type') + (fixed ? '' : ' → ' + nameOf(r.item)); by[k] = (by[k] || 0) + 1; }
    panel.innerHTML = head(fixed ? 'Add to ' + nameOf(fixed) : 'Check before adding') + `<div class="sum" style="grid-template-columns:repeat(auto-fit,minmax(110px,1fr))">${Object.entries(by).map(([k, n]) => `<div><b>${n}</b><span>${esc(k)}</span></div>`).join('') || '<div><b>0</b><span>new names</span></div>'}</div>
      <label>Room / location for names without one (optional)<input id="pr" value="${esc(room)}"></label>
      <h3>Monitors on each one</h3>${monField(mons)}
      <label class="ck"><input type="checkbox" id="pp"${plus ? ' checked' : ''}> Also add each one to the tally</label>
      ${(() => { const n = [...new Set(ok.map(r => r.item))].reduce((a, k) => a + Math.min(blanksOf(s, k), ok.filter(r => r.item === k).length), 0); return n ? `<label class="ck"><input type="checkbox" id="pb"${useBlank ? ' checked' : ''}> Fill in the ${n} blank one${n === 1 ? '' : 's'} already counted first</label>` : ''; })()}
      <div class="bar"><button class="btn pri" data-s="add"${ok.length ? '' : ' disabled'}>Add ${ok.length} computer${ok.length === 1 ? '' : 's'}</button><button class="btn" data-s="edit">Edit list</button></div>
      <ul class="units">${rows.map(r => `<li><div><b>${esc(r.name)}</b><span>${r.dup ? 'Already logged at this site, will skip' : esc([r.type || 'No type', fixed ? '' : nameOf(r.item), r.room].filter(Boolean).join(' · '))}</span></div></li>`).join('')}</ul>`;
  });
  panel.onchange = e => monToggle(e.target);
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    switch (b.dataset.s) {
      case 'prev': txt = $('#pt').value; build(); return redraw();
      case 'back': return back();
      case 'edit': if ($('#pb')) useBlank = $('#pb').checked; mons = monValue(); room = $('#pr').value; plus = $('#pp').checked; rows = null; return redraw();
      case 'add': {
        mons = monValue(); room = $('#pr').value.trim(); plus = $('#pp').checked;
        const ok = rows.filter(r => !r.dup), t0 = Date.now(), left = {}; if ($('#pb') && $('#pb').checked) for (const r of ok) left[r.item] = blanksOf(s, r.item);
        mut(s, () => ok.forEach((r, k) => { (s.units[r.item] = s.units[r.item] || []).push({ id: uid() + k, host: r.name, tag: r.name, kind: r.type, room: r.room || room, mons, t: t0 + k }); if (left[r.item] > 0) left[r.item]--; else if (plus) s.counts[r.item] = (s.counts[r.item] || 0) + 1; }), `Added ${ok.length} computer${ok.length === 1 ? '' : 's'}`);
        return back();
      }
    }
  };
}

/* ---------- monitors per computer, and which printers a computer uses ---------- */
const unitLabel = (u, name) => u.host || u.ip || u.tag || u.sn || name || 'Unit';
const unitsWhere = (s, test) => itemsFor(s).filter(test).flatMap(i => (s.units[i.id] || []).map(u => ({ u, item: i.name, label: unitLabel(u, i.name) })));
const sitePrinters = s => unitsWhere(s, i => !isComputer(i) && isPrinter(i));
const siteComputers = s => unitsWhere(s, isComputer);
const otherPrinters = t => String(t || '').split(/[;,]/).map(x => x.trim()).filter(Boolean);
/* Every printer a computer uses, with a key for each. One of them can be the default (u.defPrn holds its key). */
const printerLinks = (s, ids, other) => [...sitePrinters(s).filter(p => (ids || []).includes(p.u.id)).map(p => ({ key: p.u.id, label: p.label })), ...otherPrinters(other).map(n => ({ key: 'other:' + n, label: n }))];
const defaultOf = (s, u) => { const l = printerLinks(s, u.printers, u.prnOther); return l.length > 1 && l.some(p => p.key === u.defPrn) ? u.defPrn : ''; };
const printersOf = (s, u) => { const d = defaultOf(s, u); return printerLinks(s, u.printers, u.prnOther).map(p => p.label + (d && p.key === d ? '_D' : '')); };
const computersOf = (s, u) => siteComputers(s).filter(c => (c.u.printers || []).includes(u.id)).map(c => c.label + (defaultOf(s, c.u) === u.id ? ' (default)' : ''));
/* Shows the default-printer choice once a computer has two or more printers. */
function drawDefault(s, chosen) {
  const box = $('#u_defbox'); if (!box) return;
  const was = chosen ?? ($('#u_def') ? $('#u_def').value : ''), l = printerLinks(s, picked(), $('#u_prn').value);
  box.innerHTML = l.length > 1 ? `<label>Default printer<select id="u_def"><option value="">Not set</option>${l.map(p => `<option value="${esc(p.key)}"${p.key === was ? ' selected' : ''}>${esc(p.label)}</option>`).join('')}</select></label><p class="hint" style="margin:2px 0 6px">The default printer shows with _D after its name.</p>` : '';
}
const monText = n => n == null || n === '' ? '' : +n === 0 ? 'No monitor' : +n === 1 ? 'Single monitor' : +n === 2 ? 'Dual monitors' : +n === 3 ? 'Triple monitors' : n + ' monitors';
const monField = v => { const more = v != null && v !== '' && +v > 3, now = more ? 'more' : String(v ?? ''); return `<div class="seg" role="group" aria-label="Monitors">${[['0', 'None'], ['1', '1'], ['2', '2'], ['3', '3'], ['more', 'More']].map(([k, l]) => `<button type="button" data-mon="${k}" aria-pressed="${now === k}">${l}</button>`).join('')}</div><input type="hidden" id="u_mon" value="${now}"><label id="u_monbox"${more ? '' : ' hidden'}>How many monitors?<input id="u_monn" type="number" inputmode="numeric" min="4" value="${more ? +v : ''}" placeholder="e.g. 4"></label>`; };
const monSync = () => { const v = $('#u_mon') && $('#u_mon').value; panel.querySelectorAll('[data-mon]').forEach(b => b.setAttribute('aria-pressed', b.dataset.mon === v)); if ($('#u_monbox')) $('#u_monbox').hidden = v !== 'more'; };
panel.addEventListener('click', e => { const b = e.target.closest('[data-mon]'); if (b) { const m = $('#u_mon'); m.value = m.value === b.dataset.mon ? '' : b.dataset.mon; monSync(); } });
const monValue = () => { const v = $('#u_mon').value; return v === '' ? '' : v === 'more' ? (parseInt($('#u_monn').value) || '') : +v; };
const monToggle = () => {};
const pickList = (list, on, empty) => list.length ? `<div class="picks">${list.map(x => `<label class="ck"><input type="checkbox" data-link="${esc(x.u.id)}"${on(x.u) ? ' checked' : ''}> <span>${esc(x.label)} <small>${esc([x.item, x.u.room, x.u.host && x.u.ip].filter(Boolean).join(' · '))}</small></span></label>`).join('')}</div>` : `<p class="hint" style="margin:2px 0 6px">${empty}</p>`;
const picked = () => [...panel.querySelectorAll('[data-link]:checked')].map(b => b.dataset.link);
/* A copy of a unit with its links written out as names, for Excel. */
const unitOut = (s, u) => ({ ...u, monOut: u.mons == null || u.mons === '' ? '' : +u.mons || 'None', prnOut: printersOf(s, u).join('; '), pcOut: computersOf(s, u).join('; '), perOut: perText(s, u).join('; ') });

/* ---------- peripherals on a computer ---------- */
const perItems = s => itemsFor(s).filter(i => !isComputer(i) && !isPrinter(i) && !/^monitors?$/i.test(i.name));
const perList = (s, per) => perItems(s).filter(i => (per || {})[i.id] > 0).map(i => ({ id: i.id, name: i.name, n: per[i.id] }));
const perText = (s, u) => perList(s, u.per).map(p => p.n + ' × ' + p.name);
const perClean = per => Object.fromEntries(Object.entries(per || {}).filter(e => e[1] > 0));
/* Which computers an item is connected to. */
const perUsers = (s, id) => unitsWhere(s, () => true).filter(c => ((c.u.per || {})[id] || 0) > 0).map(c => c.label + (c.u.per[id] > 1 ? ' (' + c.u.per[id] + ')' : ''));
const blanksOf = (s, id) => Math.max(0, (s.counts[id] || 0) - (s.units[id] || []).length);
const perRow = (i, n) => `<div class="prw" data-per="${esc(i.id)}"><span>${esc(i.name)}</span><button type="button" data-s="pdec" aria-label="One less ${esc(i.name)}">−</button><output>${n || 0}</output><button type="button" class="pl" data-s="pinc" aria-label="One more ${esc(i.name)}">+</button></div>`;
function perBox(s, per, title, note, self) {
  const all = perItems(s).filter(i => i.id !== self), top = all.filter(i => /peripheral/i.test(i.group || '') || per[i.id] > 0).sort((a, b) => (per[b.id] > 0) - (per[a.id] > 0)), rest = all.filter(i => !top.includes(i));
  return `${title ? `<h3>${title}</h3>` : ''}<div class="picks" id="perbox" style="max-height:300px;padding:0 6px 0 12px">${top.map(i => perRow(i, per[i.id])).join('') || '<p class="hint">No peripherals on your master list yet.</p>'}</div>
  ${rest.length ? `<label>Something else<select id="per_more"><option value="">Pick an item to add…</option>${rest.map(i => `<option value="${esc(i.id)}">${esc(i.name)}</option>`).join('')}</select></label>` : ''}
  <label>Not listed? Type it<span class="addrow" style="margin:4px 0"><input id="per_new" autocomplete="off" placeholder="e.g. Foot pedal"><button type="button" class="btn" data-s="pnew">Add</button></span></label>
  <label class="ck"><input type="checkbox" id="per_keep"> Put typed ones on the master list for every site</label>
  <label class="ck"><input type="checkbox" id="per_t" checked> ${note}</label>`;
}
/* Adds a peripheral by typed name, making it an item at this site (or on the master list) if it's new. */
function perNew(s, per, self) {
  const box = $('#per_new'), name = box.value.trim().slice(0, 60); if (!name) return box.focus();
  let i = itemsFor(s).find(x => x.name.toLowerCase() === name.toLowerCase());
  if (i && i.id === self) return toast('That’s the item you’re in');
  if (i && !perItems(s).some(x => x.id === i.id)) return toast(`“${i.name}” is its own item on the tally, so log it there`);
  if (!i) {
    i = { id: uid(), name };
    if ($('#per_keep').checked) { i.group = 'Peripherals'; master.items.push(i); persist('master'); } else mut(s, () => s.extra.push(i));
  }
  per[i.id] = (per[i.id] || 0) + 1;
  const row = [...panel.querySelectorAll('[data-per]')].find(r => r.dataset.per === i.id);
  if (row) row.querySelector('output').textContent = per[i.id];
  else { $('#perbox').insertAdjacentHTML('afterbegin', perRow(i, per[i.id])); const o = [...panel.querySelectorAll('#per_more option')].find(o => o.value === i.id); if (o) o.remove(); $('#perbox').scrollTop = 0; }
  box.value = ''; toast(`${i.name}: ${per[i.id]}. Save to update the tally.`);
}
panel.addEventListener('keydown', e => { const b = e.key === 'Enter' && { per_new: 'pnew', nf: 'nfadd' }[e.target.id]; if (b) { e.preventDefault(); panel.querySelector(`[data-s=${b}]`).click(); } });
/* Handles + and − in the peripherals box. */
function perClick(b, per) {
  if (!/^p(inc|dec)$/.test(b.dataset.s)) return false;
  const r = b.closest('[data-per]'), id = r.dataset.per; per[id] = Math.max(0, (per[id] || 0) + (b.dataset.s === 'pinc' ? 1 : -1)); r.querySelector('output').textContent = per[id]; return true;
}
function perPick(s, t, per) {
  if (t.id !== 'per_more' || !t.value) return;
  const i = perItems(s).find(x => x.id === t.value); per[i.id] = (per[i.id] || 0) + 1;
  $('#perbox').insertAdjacentHTML('afterbegin', perRow(i, per[i.id])); t.querySelector(`option[value="${CSS.escape(i.id)}"]`).remove(); t.value = ''; $('#perbox').scrollTop = 0;
}
/* Moves the main tally by the difference between two sets of peripherals. Returns what changed, in words. */
function perTally(s, was, now) {
  const out = [];
  for (const id of new Set([...Object.keys(was || {}), ...Object.keys(now || {})])) {
    const i = perItems(s).find(x => x.id === id), d = ((now || {})[id] || 0) - ((was || {})[id] || 0); if (!d || !i) continue;
    const c = Math.max(0, (s.counts[id] || 0) + d); if (c) s.counts[id] = c; else delete s.counts[id];
    out.push((d > 0 ? '+' : '−') + Math.abs(d) + ' ' + i.name);
  }
  return out.join(', ');
}

/* ---------- sections of the info form ---------- */
const SEC = { tag: [216, 'M4 4h8l8 8-8 8-8-8z|c,8.500,8.500,1.200'], pin: [350, 'M12 21c4.500-5 6.500-8 6.500-11a6.500 6.500 0 0 0-13 0c0 3 2 6 6.500 11z|c,12,10,2.200'], screen: [190, 'M3 5h18v11H3z|M12 16v4|M8 20h8'], printer: [262, 'M7 9V4h10v5|M7 17H4V9h16v8h-3|M7 14h10v6H7z'], per: [322, 'M3 7h18v10H3z|M7 10.500h.200|M11 10.500h.200|M15 10.500h.200|M8 14h8'], info: [168, 'c,12,12,9|M12 11v5|M12 7.800v.200'], note: [40, 'M5 4h14v11l-5 5H5z|M14 20v-5h5|M8.500 9h7|M8.500 12.500h4'] };
const secIcon = k => `<span class="ic" style="--h:${SEC[k][0]}">${svg(SEC[k][1])}</span>`;
const sec = (id, icon, title, body, open) => `<details class="more" id="${id}"${open ? ' open' : ''}><summary>${secIcon(icon)}${title}</summary>${body}</details>`;
const hueOf = k => ({ clinical: 168, business: 216, bca: 352 })[String(k).toLowerCase()] ?? catOf(k).h;

/* ---------- device info: brand, model and details that fit the device ---------- */
const DETAILS = [
  [i => isComputer(i), [['os', 'Operating system', ['Windows 11', 'Windows 10']], ['ram', 'Memory', ['8 GB', '16 GB', '32 GB']], ['disk', 'Storage', ['256 GB', '512 GB', '1 TB']]]],
  [i => /printer/i.test(i.name) && isPrinter(i), [['conn', 'Connection', ['Network', 'USB', 'Wi-Fi']], ['supply', 'Toner / label type', []]]],
  [i => /monitor|\btvs?\b|projector|display/i.test(i.name) && !/arm|mount|cable|adapter/i.test(i.name), [['size', 'Screen size', ['22 in', '24 in', '27 in', '32 in']], ['conn', 'Connection', ['HDMI', 'DisplayPort', 'USB-C', 'VGA']]]],
  [i => /scanner/i.test(i.name) && !/holder|mount/i.test(i.name), [['conn', 'Connection', ['USB', 'Bluetooth', 'Cordless with base', 'Network']]]],
  [i => /\bups\b|battery/i.test(i.name), [['batt', 'Battery date', []]]],
];
const detailsFor = i => (DETAILS.find(([t]) => t(i)) || [0, []])[1];
const KNOWN = [
  [/desktop/i, 'Lenovo', 'ThinkCentre M70q Gen 5'], [/desktop/i, 'Lenovo', 'ThinkCentre M70q Gen 6'],
  [/^monitors?$/i, 'ViewSonic', 'VX2467-MHD'], [/barcode/i, 'Zebra', 'DS4608-HC'], [/document scanner/i, 'Ricoh', ''],
  [/label printer/i, 'DYMO', 'LabelWriter 550 Turbo'], [/^(printers|tabletop printers)$/i, 'HP', 'LaserJet Pro 4001dn'],
  [/webcam/i, 'Logitech', 'C920e'], [/headset/i, 'Logitech', 'H570e Dual'], [/signature/i, 'Topaz', 'SigGem 1x5'],
  [/dictation/i, 'Philips', 'SpeechMike'], [/badge reader/i, 'rf IDEAS', 'AIR ID'], [/keyboard/i, 'Seal Shield', 'Silver Storm'],
  [/credit card reader/i, 'Ingenico', 'Link/2500'], [/card reader stand/i, 'SpacePole', 'Solo M-Case'], [/\bups\b/i, 'Tripp Lite', 'SmartOnline'],
];
/* Brands and models to suggest: the usual ones, plus any already typed for this item at any site. */
function knownModels(i) {
  const m = new Map(), brands = new Set();
  const add = (b, mo) => { if (b) brands.add(b); if (mo && !m.has(mo)) m.set(mo, b || ''); };
  for (const s of Object.values(sites)) for (const u of (s.units || {})[i.id] || []) add(u.brand, u.model);
  for (const [re, b, mo] of KNOWN) if (re.test(i.name)) add(b, mo);
  return { m, brands };
}
const makeOf = u => [u.brand, u.model].filter(Boolean).join(' ');
const modelCounts = list => { const m = {}; for (const u of list || []) if (u.model || u.brand) m[makeOf(u)] = (m[makeOf(u)] || 0) + 1; return Object.entries(m).sort((a, b) => b[1] - a[1]); };
const modelsLine = list => { const c = modelCounts(list); return c.slice(0, 2).map(([k, n]) => n + ' × ' + k).join(' · ') + (c.length > 2 ? ' · +' + (c.length - 2) + ' more' : ''); };
const itemDef = (s, id) => master.items.find(i => i.id === id) || s.extra.find(i => i.id === id);
const ownFields = (i, list) => [...new Set([...(i.fields || []), ...(list || []).flatMap(u => Object.keys(u.cf || {}).filter(k => u.cf[k]))])];
const detailText = (i, u) => [...detailsFor(i).map(([k]) => u[k]), u.cond, ...Object.entries(u.cf || {}).filter(e => e[1]).map(([k, v]) => k + ': ' + v)];
const sugg = (id, l) => `<datalist id="${id}">${[...l].map(v => `<option value="${esc(v)}">`).join('')}</datalist>`;
const brandModel = (i, u) => { const k = knownModels(i); return `<label class="wide">Model<input id="u_model" value="${esc(u.model)}" list="dl_model" autocomplete="off" placeholder="e.g. ${esc([...k.m.keys()][0] || 'model name')}"></label><label>Brand<input id="u_brand" value="${esc(u.brand)}" list="dl_brand" autocomplete="off" placeholder="e.g. ${esc([...k.brands][0] || 'Logitech')}"></label>${sugg('dl_brand', k.brands)}${sugg('dl_model', k.m.keys())}`; };
function moreInfo(i, u, list) {
  const own = ownFields(i, list);
  return `<details class="more" id="u_more"><summary>${secIcon('info')}More info</summary><div class="two">${detailsFor(i).map(([k, l, o]) => `<label>${l}<input id="u_${k}" value="${esc(u[k])}"${o.length ? ` list="dl_${k}"` : ''} autocomplete="off">${o.length ? sugg('dl_' + k, o) : ''}</label>`).join('')}<label>Condition<input id="u_cond" value="${esc(u.cond)}" list="dl_cond" autocomplete="off">${sugg('dl_cond', ['New', 'Good', 'Worn', 'Needs repair', 'Replace'])}</label>
    ${own.map((f, n) => `<label>${esc(f)}<input id="cf_${n}" data-cf="${esc(f)}" value="${esc((u.cf || {})[f])}" autocomplete="off"></label>`).join('')}</div>
    <label>Add your own info box<span class="addrow" style="margin:4px 0"><input id="nf" autocomplete="off" placeholder="e.g. Warranty ends"><button type="button" class="btn" data-s="nfadd">Add box</button></span></label>
    ${(i.fields || []).length ? `<p class="hint" style="margin:0 0 6px">Remove a box: ${i.fields.map(f => `<button type="button" class="link" data-s="nfdel" data-f="${esc(f)}">${esc(f)} ✕</button>`).join(' ')}</p>` : ''}</details>`;
}
/* Reads the brand, model and detail boxes on screen. */
function readInfo(i) {
  const v = k => { const e = $('#u_' + k); return e ? e.value.trim() : ''; }, r = { brand: v('brand'), model: v('model'), cond: v('cond') };
  for (const [k] of detailsFor(i)) r[k] = v(k);
  const cf = {}; panel.querySelectorAll('[data-cf]').forEach(e => { if (e.value.trim()) cf[e.dataset.cf] = e.value.trim(); }); r.cf = cf;
  return r;
}
const fillBrand = (i, t) => { if (t.id === 'u_model' && !$('#u_brand').value.trim()) { const b = knownModels(i).m.get(t.value.trim()); if (b) $('#u_brand').value = b; } };
/* Redraws without losing what's typed in the unit form. */
function redrawKeep(s) {
  const f = {}, on = picked(), y = panel.scrollTop, pasted = $('#i_paste') && $('#i_paste').value, opened = {}, own = {};
  panel.querySelectorAll('#uf input[id],#uf select[id]').forEach(e => { if (e.dataset.cf) own[e.dataset.cf] = e.value; else if (e.id !== 'nf') f[e.id] = e.type === 'checkbox' ? e.checked : e.value; });
  panel.querySelectorAll('details[id]').forEach(e => { opened[e.id] = e.open; });
  redraw();
  for (const [k, v] of Object.entries(f)) { const e = $('#' + k); if (e && k !== 'u_def') { if (e.type === 'checkbox') e.checked = v; else e.value = v; } }
  panel.querySelectorAll('[data-cf]').forEach(e => { if (own[e.dataset.cf] != null) e.value = own[e.dataset.cf]; });
  panel.querySelectorAll('[data-link]').forEach(e => { e.checked = on.includes(e.dataset.link); });
  monSync(); if (pasted && $('#i_paste')) $('#i_paste').value = pasted; for (const [k, v] of Object.entries(opened)) { const e = $('#' + k); if (e) e.open = v; }
  drawDefault(s, f.u_def || ''); panel.scrollTop = y;
}
/* Adds or removes one of the person's own info boxes. Returns true if handled. */
function ownBox(s, id, b) {
  const d = itemDef(s, id); if (!d || !/^nf(add|del)$/.test(b.dataset.s)) return false;
  const save = () => master.items.includes(d) ? persist('master') : persist('site:' + s.id);
  if (b.dataset.s === 'nfadd') {
    const n = $('#nf').value.trim().slice(0, 40); if (!n) { $('#nf').focus(); return true; }
    if (ownFields(d, s.units[id]).some(f => f.toLowerCase() === n.toLowerCase())) { toast('That box is already there'); return true; }
    if (RESERVED.has(n.toLowerCase())) { toast('There’s already a box called that'); return true; }
    d.fields = [...(d.fields || []), n]; save(); redrawKeep(s); const e = [...panel.querySelectorAll('[data-cf]')].find(e => e.dataset.cf === n); if (e) e.focus();
  } else {
    const f = b.dataset.f;
    if (Object.values(sites).some(x => ((x.units || {})[id] || []).some(u => (u.cf || {})[f]))) { toast(`“${f}” is filled in on some units, so it stays. Clear those first.`); return true; }
    d.fields = d.fields.filter(x => x !== f); save(); redrawKeep(s);
  }
  return true;
}
/* Puts the same brand, model and details on many logged units at once. */
function bulkSheet(id) {
  const s = fix(sites[cur]), i = itemsFor(s).find(x => x.id === id), list = s.units[id] || [], on = new Set(list.filter(u => !u.model).map(u => u.id));
  if (!on.size) list.forEach(u => on.add(u.id));
  const per = {};
  const btn = () => { const b = panel.querySelector('[data-s=apply]'); b.textContent = `Fill in ${on.size} unit${on.size === 1 ? '' : 's'}`; b.disabled = !on.size; };
  openSheet(() => {
    panel.innerHTML = head('Fill in ' + i.name) + `<p class="hint" style="margin-top:0">Whatever you type goes on every ticked unit. Boxes left blank don't change anything. For peripherals, set how many each one has.</p>
    <div class="two">${brandModel(i, {})}</div>${moreInfo({ ...i, fields: [] }, {}, [{ cf: Object.fromEntries(ownFields(i, list).map(f => [f, 1])) }]).replace(/<label>Add your own[\s\S]*?<\/label>/, '').replace('<details class="more"', '<details open class="more"')}
    ${perBox(s, per, 'Peripherals on each one', 'Update the main tally too (untick if they’re already counted)', id)}
    <div class="bar"><button class="btn" data-s="all">Tick all</button><button class="btn" data-s="none">Untick all</button></div>
    <div class="picks" style="max-height:300px">${list.map(u => `<label class="ck"><input type="checkbox" data-b="${esc(u.id)}"${on.has(u.id) ? ' checked' : ''}> <span>${esc(u.host || u.tag || u.sn || 'Unit')} <small>${esc([makeOf(u), u.room].filter(Boolean).join(' · ') || 'no model yet')}</small></span></label>`).join('')}</div>
    <div class="bar"><button class="btn pri" data-s="apply"></button><button class="btn" data-s="back">Back</button></div>`;
    btn();
  });
  panel.onchange = e => { const t = e.target; fillBrand(i, t); perPick(s, t, per); if (t.dataset.b) { t.checked ? on.add(t.dataset.b) : on.delete(t.dataset.b); btn(); } };
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    if (perClick(b, per)) return;
    if (b.dataset.s === 'pnew') return perNew(s, per, id);
    if (b.dataset.s === 'back') return itemSheet(id);
    if (b.dataset.s === 'all' || b.dataset.s === 'none') { panel.querySelectorAll('[data-b]').forEach(x => { x.checked = b.dataset.s === 'all'; x.checked ? on.add(x.dataset.b) : on.delete(x.dataset.b); }); return btn(); }
    const r = readInfo(i), { cf, ...top } = r, set = Object.entries(top).filter(x => x[1]), add = perClean(per), tally = $('#per_t').checked;
    if (!set.length && !Object.keys(cf).length && !Object.keys(add).length) return toast('Type a brand, model or other info first');
    mut(s, () => { for (const u of s.units[id]) if (on.has(u.id)) { for (const [k, v] of set) u[k] = v; if (Object.keys(cf).length) u.cf = { ...(u.cf || {}), ...cf }; if (Object.keys(add).length) { const now = { ...(u.per || {}), ...add }; if (tally) perTally(s, u.per, now); u.per = now; } } }, `Filled in ${on.size} unit${on.size === 1 ? '' : 's'}`);
    itemSheet(id);
  };
}

function itemSheet(id) {
  const s = fix(sites[cur]); let editing = null, per = {}, perFor = null, allBlank = false, tab = (s.units[id] || []).length ? 'list' : 'add';
  const it = () => itemsFor(s).find(i => i.id === id);
  if (!it()) return;
  openSheet(() => {
    const i = it(); if (!i) return closeSheet();
    const pc = isComputer(i), cr = isCardReader(i), pr = !pc && isPrinter(i);
    const c = s.counts[id] || 0, t = s.targets[id] ?? '', u = s.units[id] || [], ed = editing && u.find(x => x.id === editing) || {}, filling = editing === 'blank', blanks = blanksOf(s, id), users = perUsers(s, id), using = [...new Set(users)].map(x => { const n = users.filter(y => y === x).length; return n > 1 ? x + ' × ' + n : x; });
    if (perFor !== (editing || 'new')) { perFor = editing || 'new'; per = { ...(ed.per || {}) }; }
    const has = u.length, logged = u.slice().reverse();
    const nameBoxes = pc ? `<label class="wide">Computer name / asset tag<input id="u_host" value="${esc(ed.host)}" autocomplete="off" autocapitalize="characters" placeholder="e.g. E263311301"></label>`
      : pr ? `<label>Printer name<input id="u_host" value="${esc(ed.host)}" autocomplete="off" autocapitalize="characters" placeholder="Print queue name"></label><label>IP address<input id="u_ip" value="${esc(ed.ip)}" autocomplete="off" inputmode="decimal" placeholder="e.g. 10.20.30.40"></label>`
      : `<label>Asset tag<input id="u_tag" value="${esc(ed.tag)}" autocomplete="off"></label><label>Device name<input id="u_host" value="${esc(ed.host)}" autocomplete="off" autocapitalize="characters"></label>`;
    const tagBox = pc ? `<label>Asset tag, if different<input id="u_tag" value="${esc(ed.tag && ed.tag !== ed.host ? ed.tag : '')}" autocomplete="off" autocapitalize="characters"></label>` : pr ? `<label>Asset tag<input id="u_tag" value="${esc(ed.tag)}" autocomplete="off"></label>` : '';
    const perN = Object.values(per).reduce((a, n) => a + n, 0), prn = pc ? sitePrinters(s) : [];
    const form = `<form id="uf">
    ${sec('u_s1', 'tag', 'What it is', `<div class="two">${nameBoxes}${brandModel(i, ed)}<label>Serial number<input id="u_sn" value="${esc(ed.sn)}" autocomplete="off" autocapitalize="characters"></label>${tagBox}${cr ? `<label>Terminal ID (TID)<input id="u_tid" value="${esc(ed.tid)}" autocomplete="off" autocapitalize="characters"></label>` : ''}<label>Type<input id="u_kind" value="${esc(ed.kind)}" list="kinds" placeholder="e.g. Clinical"></label></div>`, 1)}
    ${sec('u_s2', 'pin', 'Where it is', `<div class="two"><label>Room / location<input id="u_room" value="${esc(ed.room)}" placeholder="e.g. Exam 2"></label><label>Port / connected to<input id="u_port" value="${esc(ed.port)}" placeholder="e.g. A 34"></label><label class="wide">MAC address<input id="u_mac" value="${esc(ed.mac)}" autocomplete="off" autocapitalize="characters" placeholder="e.g. 00:1A:2B:3C:4D:5E"></label></div>`, 1)}
    ${pc ? sec('u_s3', 'screen', 'Monitors', monField(ed.mons), 1) : ''}
    ${pc ? sec('u_s4', 'printer', 'Printers it uses', `${pickList(prn, x => (ed.printers || []).includes(x.id), 'No printers logged at this site yet. Log one under a printer item and it shows up here to tick.')}<label>Other printer (not logged)<input id="u_prn" value="${esc(ed.prnOther)}" autocomplete="off" placeholder="Printer name"></label><div id="u_defbox"></div>`, prn.length || ed.prnOther) : ''}
    ${pr ? sec('u_s4', 'screen', 'Computers that use it', pickList(siteComputers(s), x => !!editing && (x.printers || []).includes(editing), 'No computers logged at this site yet.'), 1) : ''}
    ${sec('u_perd', 'per', pc ? 'Peripherals' : 'Peripherals on this device', perBox(s, per, '', 'Update the main tally too (untick if they’re already counted)', id), pc || perN)}
    ${moreInfo(i, ed, u)}
    ${sec('u_s5', 'note', 'Note', `<label>Unit note<input id="u_note" value="${esc(ed.note)}" placeholder="Who uses it, what it needs…"></label>`, 1)}
    <datalist id="kinds">${[...new Set(rules().map(r => r.type).filter(Boolean))].map(k => `<option value="${esc(k)}">`).join('')}</datalist>
    ${(!editing || filling) && !pc && !pr ? '<label>How many exactly like this?<input id="u_qty" type="number" inputmode="numeric" min="1" max="200" value="1"></label>' : ''}
    <div class="save">${editing ? '<button type="button" class="btn" data-s="ucancel">Cancel</button>' : '<label class="ck"><input type="checkbox" id="u_plus" checked> Add to tally</label>'}<button class="btn pri">${editing ? 'Save' : pc ? 'Log computer' : 'Log it'}</button></div></form>`;
    if (editing) { panel.innerHTML = head(i.name, i) + `<p class="editing" id="u_head">${filling ? 'Fill in a blank one' : 'Editing ' + esc(ed.host || ed.tag || ed.sn || makeOf(ed) || 'this one')}</p>` + form; }
    else {
      const tabs = [['add', 'Add'], ['list', `Logged <b>${has}</b>`], ...(pc ? [['paste', 'Paste']] : []), ['set', 'Notes']];
      const pane = (t, h) => `<section data-tab="${t}"${tab === t ? '' : ' hidden'}>${h}</section>`;
      panel.innerHTML = head(i.name, i) + `<div class="big"><button data-s="dec" aria-label="Remove one">−</button><output>${c}</output><button data-s="inc" class="pl" aria-label="Add one">+</button></div>
      ${t ? `<div class="goalrow"><span class="goal${c >= t ? ' met' : ''}"><i style="width:${Math.min(100, c / t * 100)}%"></i></span><span>${c} of ${t}</span></div>` : ''}
      ${blanks ? `<ul class="units blanks">${Array.from({ length: allBlank ? blanks : Math.min(3, blanks) }, (_, n) => `<li><div><b>Blank ${n + 1}</b><span>Counted, no info yet</span></div><button data-s="fill">Fill in</button><button data-s="unblank" aria-label="Remove this blank one">✕</button></li>`).join('')}${blanks > 3 ? `<li><button data-s="allblank" style="flex:1">${allBlank ? 'Show fewer' : `Show ${blanks - 3} more blank`}</button></li>` : ''}</ul>` : ''}
      ${using.length ? `<p class="hint" style="margin-top:0">Connected to: ${esc(using.join(', '))}</p>` : ''}
      <div class="tabs" role="tablist">${tabs.map(([k, l]) => `<button role="tab" data-s="tab" data-t="${k}" aria-selected="${tab === k}">${l}</button>`).join('')}</div>` +
      pane('add', form) +
      pane('list', has ? `<ul class="units cardsl">${logged.map(x => `<li data-u="${esc(x.id)}"><div><b>${esc(x.host || x.tag || x.sn || makeOf(x) || 'Unit')}</b>${x.kind ? ` <em style="--h:${hueOf(x.kind)}">${esc(x.kind)}</em>` : ''}<span>${[(x.host || x.tag || x.sn) && makeOf(x), x.tag && x.tag !== x.host && 'Tag ' + x.tag, x.sn && 'SN ' + x.sn, x.ip && 'IP ' + x.ip, x.mac && 'MAC ' + x.mac, x.tid && 'TID ' + x.tid, x.room, x.port && 'Port ' + x.port, pc && monText(x.mons), ...perText(s, x), pc && printersOf(s, x).length && 'Prints to ' + printersOf(s, x).join(', '), pr && computersOf(s, x).length && 'Used by ' + computersOf(s, x).join(', '), ...detailText(i, x), x.note].filter(Boolean).map(esc).join(' · ') || 'No details'}</span></div><button data-s="uedit">Edit</button><button data-s="udel" aria-label="Delete unit">✕</button></li>`).join('')}</ul><button class="btn" data-s="bulk" style="width:100%;margin-top:12px">Fill in brand, model and info on several</button>` : '<p class="empty">Nothing logged yet. Use the Add tab to save details like model, serial and room.</p>') +
      (pc ? pane('paste', `<p class="hint" style="margin-top:0">Paste a list like S263311301, E263311301. Each one is saved with that name and asset tag, and your name rules set its type.</p><label>Computer names<textarea id="i_paste" rows="6" placeholder="S263311301&#10;E263311301 Room 12" autocapitalize="characters"></textarea></label><button class="btn pri" data-s="paste" style="width:100%;margin-top:8px">Preview names</button>`) : '') +
      pane('set', `<div class="two"><label>Exact count<input id="i_c" type="number" inputmode="numeric" min="0" value="${c}"></label><label>Target / expected<input id="i_t" type="number" inputmode="numeric" min="0" value="${esc(t)}" placeholder="Optional"></label></div>
      <label>Notes for this item at this site<textarea id="i_n" rows="4" placeholder="e.g. 3 in storage, 2 need new power bricks">${esc(s.inotes[id])}</textarea></label>
      ${i.x ? `<h3>Extra item</h3><label>Name<input id="x_n" value="${esc(i.name)}"></label><div class="bar"><button class="btn" data-s="promote">Move to master list</button><button class="btn" data-s="xdel" style="color:var(--ac)">Remove from this site</button></div>` : ''}`);
    }
    if (pc) { drawDefault(s, ed.defPrn || ''); $('#u_prn').oninput = () => drawDefault(s); }
    $('#uf').onsubmit = e => {
      e.preventDefault(); const v = k => $('#u_' + k).value.trim(), typing = document.activeElement && document.activeElement.matches('#uf input');
      const rec = { tag: v('tag'), sn: v('sn'), host: v('host'), room: v('room'), port: v('port'), note: v('note'), kind: v('kind'), mac: v('mac').toUpperCase(), ...(cr ? { tid: v('tid') } : {}), ...(pr ? { ip: v('ip').replace(/\s+/g, '') } : {}) };
      if (pc) { rec.host = rec.host.toUpperCase(); rec.tag = (rec.tag || rec.host).toUpperCase(); if (!rec.host) rec.host = rec.tag; if (!rec.kind && rec.host) rec.kind = classify(rec.host).type; }
      const links = picked(); Object.assign(rec, readInfo(i)); let moved = '';
      rec.per = perClean(per);
      const tally = (was, times = 1) => { if ($('#per_t').checked) moved = perTally(s, was, Object.fromEntries(Object.entries(rec.per).map(([k, n]) => [k, n * times]))); };
      if (pc) Object.assign(rec, { mons: monValue(), prnOther: $('#u_prn').value.trim(), printers: links, defPrn: $('#u_def') ? $('#u_def').value : '' });
      const link = uidNow => { if (pr) for (const { u: c } of siteComputers(s)) { const has = (c.printers || []).includes(uidNow), want = links.includes(c.id); if (want && !has) c.printers = [...(c.printers || []), uidNow]; if (!want && has) { c.printers = c.printers.filter(x => x !== uidNow); if (c.defPrn === uidNow) c.defPrn = ''; } } };
      if (!Object.entries(rec).some(([k, v]) => v && typeof v === 'object' ? Object.values(v).some(Boolean) : v || v === 0)) return $('#u_' + (pc || pr ? 'host' : 'tag')).focus();
      if (editing && !filling) { mut(s, () => { const x = s.units[id].find(x => x.id === editing); tally(x.per); Object.assign(x, rec); link(editing); }); toast(moved ? 'Saved. Tally: ' + moved : 'Saved', true); editing = null; tab = 'list'; redraw(); panel.scrollTop = 0; }
      else {
        const qty = $('#u_qty') ? Math.min(200, Math.max(1, parseInt($('#u_qty').value) || 1)) : 1;
        if (qty > 1 && (rec.host || rec.tag || rec.sn || rec.mac)) return toast('A name, tag, serial or MAC belongs to one device. Clear it, or set how many to 1.');
        const plus = !filling && $('#u_plus').checked, nid = uid(); mut(s, () => { for (let n = 1; n < qty; n++) (s.units[id] = s.units[id] || []).push({ id: uid() + n, ...clone(rec), t: Date.now() }); (s.units[id] = s.units[id] || []).push({ id: nid, ...rec, t: Date.now() }); link(nid); tally({}, qty); if (filling) s.counts[id] = Math.max(s.counts[id] || 0, s.units[id].length); if (plus) s.counts[id] = (s.counts[id] || 0) + qty; }); toast((filling ? 'Filled in' : qty > 1 ? qty + ' units logged' : 'Unit logged') + (plus ? ', tally +' + qty : '') + (moved ? '. Tally: ' + moved : ''), true); per = {}; perFor = null; const wasFilling = filling; editing = null; if (wasFilling) tab = 'list'; redraw(); panel.scrollTop = 0; if (wasFilling) return; if (typing) $('#u_' + (pc || pr ? 'host' : 'tag')).focus(); }
    };
  });
  sheetItem = id; if (view === 'site') { fill(); const r = app.querySelector('.row.sel'); if (r) r.scrollIntoView({ block: 'nearest' }); }
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return; const li = b.closest('[data-u]'), uu = li && li.dataset.u;
    switch (b.dataset.s) {
      case 'inc': mut(s, () => s.counts[id] = (s.counts[id] || 0) + 1); return redrawKeep(s);
      case 'pinc': case 'pdec': return perClick(b, per);
      case 'tab': tab = b.dataset.t; panel.querySelectorAll('[data-tab]').forEach(x => { x.hidden = x.dataset.tab !== tab; }); panel.querySelectorAll('[role=tab]').forEach(x => x.setAttribute('aria-selected', x === b)); return;
      case 'pnew': return perNew(s, per, id);
      case 'fill': editing = 'blank'; redraw(); panel.scrollTop = 0; return;
      case 'unblank': mut(s, () => { s.counts[id]--; if (!s.counts[id]) delete s.counts[id]; }, 'Removed one from the tally'); return redrawKeep(s);
      case 'allblank': allBlank = !allBlank; return redrawKeep(s);
      case 'bulk': return bulkSheet(id);
      case 'nfadd': case 'nfdel': return ownBox(s, id, b);
      case 'dec': if (s.counts[id]) mut(s, () => { s.counts[id]--; if (!s.counts[id]) delete s.counts[id]; }); return redrawKeep(s);
      case 'paste': { const t = $('#i_paste').value; if (!t.trim()) return $('#i_paste').focus(); return pasteSheet(id, t); }
      case 'uedit': editing = uu; redraw(); panel.scrollTop = 0; return;
      case 'ucancel': editing = null; redraw(); panel.scrollTop = 0; return;
      case 'udel': mut(s, () => s.units[id] = s.units[id].filter(x => x.id !== uu), 'Info removed. It’s still counted, as a blank line.'); return redraw();
      case 'promote': { const i = it(); mut(s, () => s.extra = s.extra.filter(x => x.id !== id)); master.items.push({ id, name: i.name, group: 'Other' }); persist('master'); toast(`“${i.name}” is now on the master list`); return closeSheet(); }
      case 'xdel': { const i = it(); mut(s, () => { s.extra = s.extra.filter(x => x.id !== id); delete s.counts[id]; delete s.units[id]; delete s.targets[id]; delete s.inotes[id]; }, `Removed “${i.name}”`); return closeSheet(); }
    }
  };
  panel.onchange = e => {
    const t = e.target;
    monToggle(t); fillBrand(it() || {}, t); perPick(s, t, per);
    if (t.dataset.link) drawDefault(s);
    if (t.id === 'i_c') { const n = Math.max(0, parseInt(t.value) || 0); mut(s, () => { if (n) s.counts[id] = n; else delete s.counts[id]; }); redrawKeep(s); }
    if (t.id === 'i_t') { const n = parseInt(t.value); mut(s, () => { if (n > 0) s.targets[id] = n; else delete s.targets[id]; }); }
    if (t.id === 'i_n') { const v = t.value.trim(); mut(s, () => { if (v) s.inotes[id] = v; else delete s.inotes[id]; }); }
    if (t.id === 'x_n') { const v = t.value.trim(); if (v) mut(s, () => s.extra.find(x => x.id === id).name = v); redraw(); }
  };
}

/* ---------- purchase order import ---------- */

/* one-time list updates */
function migrateMaster() {
  const mig = master.mig || []; if (mig.includes('cc1')) return false;
  const items = master.items;
  let st = items.find(i => /^payment terminal stands$/i.test(i.name)) || items.find(i => /^card reader stands$/i.test(i.name));
  if (st) items.splice(items.indexOf(st), 1); else st = { id: uid(), name: 'Card reader stands' };
  st.name = 'Card reader stands'; st.group = 'Payments';
  let rd = items.find(i => /credit card reader/i.test(i.name));
  if (rd) items.splice(items.indexOf(rd), 1); else rd = { id: uid(), name: 'Credit card readers' };
  rd.group = 'Payments';
  let at = -1; items.forEach((i, k) => { if (i.group === 'Peripherals') at = k; });
  items.splice(at < 0 ? items.length : at + 1, 0, rd, st);
  master.mig = [...mig, 'cc1'];
  return true;
}
const isPrinter = i => i && /printer/i.test(i.name) && !/toner|label rolls|supplies|stand/i.test(i.name);
const isCardReader = i => i && /credit card reader|card terminal|payment terminals?$/i.test(i.name);
const DESC_MAP = [
  [/USB EXTENSION/, 'USB extension cables', 'Cables'],
  [/SCANNER HOLDER|FORKED SCANNER/, 'Scanner holders', 'Mounting'],
  [/CRADLE|TECH BOX/, 'Tech box cradles', 'Mounting'],
  [/WORK SURFACE/, 'Arm work surfaces', 'Mounting'],
  [/WALL TRACK/, 'Wall tracks', 'Mounting'],
  [/WALL ARM/, 'Wall arms', 'Mounting'],
  [/PAYMENT TERMINAL STAND|CC READER STAND|M-CASE|C-STAND|SPACEPOLE/, 'Card reader stands', 'Payments'],
  [/INGENICO|LINK ?2500|CREDIT CARD|CARD TERMINAL|PAYMENT TERMINAL|VERIFONE|\bLANE ?\d{4}\b|\bMOVE ?\d{4}\b/, 'Credit card readers', 'Payments'],
  [/MONITOR ARM|DUAL ARM|ARM MOUNT/, 'Monitor arms', 'Mounting'],
  [/WALL MOUNT/, 'Wall mounts', 'Mounting'],
  [/VESA|MOUNT|BRACKET/, 'VESA mounts', 'Mounting'],
  [/DOCK/, 'Docking stations', 'Peripherals'],
  [/USB.*HUB|\bHUB\b/, 'USB hubs', 'Peripherals'],
  [/SURGE/, 'Surge protectors', 'Power'],
  [/\bUPS\b|BATTERY BACKUP/, 'UPS / battery backups', 'Power'],
  [/EXTENSION CORD|POWER STRIP/, 'Power extension cords', 'Cables'],
  [/USB A[- ]?B\b|USB A B\b|A TO B|USB-B/, 'USB A-B cables', 'Cables'],
  [/POWER CABLE|POWER CORD/, 'Power cables', 'Cables'],
  [/HOOK AND LOOP|HOOK & LOOP|CABLE (TIE|WRAP|MANAGEMENT)|VELCRO|ZIP TIE/, 'Cable ties / velcro', 'Cables'],
  [/CAT ?6|CAT ?5|PATCH CABLE|ETHERNET|NETWORK CABLE/, 'Cat 6 patch cables', 'Cables'],
  [/DISPLAYPORT TO HDMI|DP TO HDMI|ADAPTER|CONVERTER/, 'DisplayPort to HDMI adapters', 'Cables'],
  [/HDMI|DISPLAYPORT|\bDP\b|VGA|DVI/, 'HDMI cables', 'Cables'],
  [/HEADSET|\bH\d{3}E?\b|EARBUD/, 'Headsets', 'Peripherals'],
  [/DICTATION|SPEECHMIKE/, 'Dictation microphones', 'Peripherals'],
  [/WEB ?CAM|\bC9\d\dE?\b|BRIO|CAMERA/, 'Webcams', 'Peripherals'],
  [/RFID|BADGE|PROX|CARD READER|AIR ?ID/, 'Badge readers', 'Peripherals'],
  [/SIGNATURE|SIG CAPTURE|SIG GEM|TOPAZ/, 'Signature pads', 'Peripherals'],
  [/BARCODE|HONEYWELL|\bDS\d{4}/, 'Barcode scanners', 'Peripherals'],
  [/SCANNER/, 'Document scanners', 'Peripherals'],
  [/KEYBOARD/, 'Keyboards', 'Peripherals'],
  [/\bMOUSE\b|\bMICE\b/, 'Mice', 'Peripherals'],
  [/WRISTBAND/, 'Wristband printers', 'Printing'],
  [/LABEL PRINTER|LABELWRITER|\bZD\d{3}/, 'Label printers', 'Printing'],
  [/\bLABELS?\b|LABEL ROLL/, 'Label rolls', 'Printing'],
  [/TONER|INK CARTRIDGE/, 'Toner / supplies', 'Printing'],
  [/PRINTER|LASER ?JET/, 'Printers', 'Printing'],
  [/\bTV\b|TELEVISION/, 'TVs', 'Displays'],
  [/PROJECTOR/, 'Projectors', 'Displays'],
  [/LAPTOP|NOTEBOOK|THINKPAD|LATITUDE|ELITEBOOK|PROBOOK/, 'Laptops', 'Computers'],
  [/ALL[- ]IN[- ]ONE|\bAIO\b/, 'All-in-ones', 'Computers'],
  [/THIN CLIENT|WYSE|IGEL/, 'Thin clients', 'Computers'],
  [/\bM\d{2,3}Q\b|TINY|THINKCENTRE|OPTIPLEX|ELITEDESK|PRODESK|DESKTOP|MICRO PC|MINI PC/, 'Desktop computers', 'Computers'],
  [/MONITOR|\bLED\b|\bLCD\b|\d{2} ?IN\b|\d{2}"|VIEWSONIC|DISPLAY/, 'Monitors', 'Displays'],
  [/ACCESS POINT/, 'Access points', 'Network'],
  [/SWITCH/, 'Network switches', 'Network'],
  [/SPEAKER/, 'Speakers', 'Peripherals'],
  [/PHONE/, 'Desk phones', 'Phones'],
];
function mapDesc(desc) {
  const D = String(desc).toUpperCase();
  for (const [re, name, group] of DESC_MAP) if (re.test(D)) return { name, group };
  const words = String(desc).toLowerCase().replace(/[^a-z0-9 .\/-]/g, ' ').split(/\s+/).filter(Boolean).slice(0, 5).join(' ');
  return { name: words.charAt(0).toUpperCase() + words.slice(1) || 'Other item', group: 'Other' };
}
const UNIT_RE = /^(EA|EACH|BX|BOX|PK|PKG|CS|CASE|PR|RL|ROLL|ST|SET)\.?$/i;
function parseOrderText(text) {
  const ticket = (String(text).match(/RITM\d+/i) || [''])[0].toUpperCase();
  const lines = [], rx = /^\s*(\d{1,4})\s+(EA|EACH|BX|BOX|PK|PKG|CS|CASE|PR|RL|ROLL|ST|SET)\.?\s+(\d{4,}\s+)?(.+)$/i;
  let curL = null, cont = 0;
  for (const raw of String(text).split(/\r?\n/)) {
    const line = raw.replace(/\t+/g, ' ').trim();
    if (!line) { curL = null; continue; }
    const m = line.match(rx);
    if (m) { curL = { qty: +m[1], itemId: (m[3] || '').trim(), desc: m[4].trim() }; lines.push(curL); cont = 0; continue; }
    if (curL && cont < 3 && line === line.toUpperCase() && /[A-Z]/.test(line) && !/^(RITM|REQ|BB|PO|INC)\d/i.test(line) && !/^\d+ of \d+$/i.test(line) && !/ACQUISITION|SHIP TO|BILL TO/i.test(line)) { curL.desc += ' ' + line; cont++; }
    else curL = null;
  }
  if (!lines.length) for (const raw of String(text).split(/\r?\n/)) { const m = raw.trim().match(/^(\d{1,4})\s*[x×]?\s+([A-Za-z].{3,})$/); if (m) lines.push({ qty: +m[1], itemId: '', desc: m[2].trim() }); }
  return { ticket, lines };
}
function orderFromOcrLines(res) {
  const L = (res.lines || []).map(l => ({ ...l, t: String(l.t).trim(), cy: (l.y + l.b) / 2, h: l.b - l.y }));
  const ticket = ((L.find(l => /RITM\d+/i.test(l.t)) || {}).t || '').match(/RITM\d+/i)?.[0]?.toUpperCase() || '';
  const anchors = L.filter(l => UNIT_RE.test(l.t)).sort((a, b) => a.y - b.y);
  if (!anchors.length) {
    const rows = []; for (const l of [...L].sort((a, b) => a.y - b.y)) { const r = rows.find(r => Math.abs(r.cy - l.cy) < l.h * 0.6); if (r) r.items.push(l); else rows.push({ cy: l.cy, items: [l] }); }
    return parseOrderText(rows.map(r => r.items.sort((a, b) => a.x - b.x).map(i => i.t).join(' ')).join('\n'));
  }
  const lines = anchors.map((a, k) => {
    const same = l => Math.abs(l.cy - a.cy) < a.h * 0.8;
    const qty = L.filter(l => l.r <= a.x + 2 && same(l) && /^\d{1,4}$/.test(l.t)).sort((p, q) => q.r - p.r)[0];
    const id = L.filter(l => l.x >= a.r - 2 && same(l) && /^\d{4,}$/.test(l.t)).sort((p, q) => p.x - q.x)[0];
    const left = (id ? id.r : a.r) + 4, top = a.y - a.h * 0.6, bottom = anchors[k + 1] ? anchors[k + 1].y - a.h * 0.6 : a.b + a.h * 6;
    const desc = L.filter(l => l !== id && l.x >= left && l.y >= top && l.y < bottom && !/^\d+ of \d+$/i.test(l.t) && !/^(RITM|BB)\d/i.test(l.t))
      .sort((p, q) => Math.abs(p.y - q.y) < a.h * 0.5 ? p.x - q.x : p.y - q.y).map(l => l.t).join(' ');
    return { qty: qty ? +qty.t : 1, itemId: id ? id.t : '', desc };
  }).filter(l => l.desc);
  return { ticket, lines };
}

function orderSheet() {
  const s = fix(sites[cur]); let rows = null, ticket = '', reading = false, mode = 'target', notes = true, toM = true;
  const opts = r => {
    const list = [...master.items, ...s.extra.map(x => ({ ...x, group: 'Only at this site' }))];
    return list.map(i => `<option value="${esc(i.id)}"${r.sel === i.id ? ' selected' : ''}>${esc(i.name)}</option>`).join('') + `<option value="new"${r.sel === 'new' ? ' selected' : ''}>New item: ${esc(r.newName)}</option>`;
  };
  const load = o => {
    ticket = o.ticket || '';
    rows = (o.lines || []).filter(l => l.desc).map(l => {
      const m = mapDesc(l.desc), ex = findMaster(m.name) || s.extra.find(x => x.name.toLowerCase() === m.name.toLowerCase());
      return { qty: Math.max(1, parseInt(l.qty) || 1), desc: l.desc, itemId: l.itemId || '', crossed: !!l.crossed, on: true, newName: m.name, group: m.group, sel: ex ? ex.id : 'new' };
    });
    if (!rows.length) { rows = null; toast('Couldn’t find any order lines. Try a clearer picture, or paste the text.'); }
  };
  openSheet(() => {
    if (!rows) {
      panel.innerHTML = head('Import purchase order') + `<p class="hint" style="margin-top:0">Take a photo or pick a screenshot of the order, or paste its text. Each line is matched to an item (a ViewSonic 24" goes to Monitors, a Tiny VESA mount to VESA mounts). You check everything before it's added. For a multi-page order, import each page; quantities add up.</p>
      <label class="btn pri filebtn">${reading ? 'Reading the order…' : 'Photo or screenshot'}<input type="file" accept="image/*" id="of" hidden${reading ? ' disabled' : ''}></label>
      <label>Or paste the order text<textarea id="ot" rows="6" placeholder="13 EA 8475733 VIEWSONIC VX2467-MHD-LED 24IN"></textarea></label>
      <button class="btn" data-s="parse" style="width:100%">Read pasted text</button>`;
      return;
    }
    const on = rows.filter(r => r.on);
    panel.innerHTML = head('Check the order') + `<p class="hint" style="margin-top:0">${rows.length} line${rows.length === 1 ? '' : 's'} found${ticket ? ' · ' + esc(ticket) : ''}. Untick lines you don't want and fix any item that's matched wrong.</p>
    <div class="radio"><label class="ck"><input type="radio" name="om" value="target"${mode === 'target' ? ' checked' : ''}> Quantities are targets (expected)</label><label class="ck"><input type="radio" name="om" value="count"${mode === 'count' ? ' checked' : ''}> Add to counts</label></div>
    <label class="ck"><input type="checkbox" id="onotes"${notes ? ' checked' : ''}> Save the order descriptions in each item's notes</label>
    <label class="ck"><input type="checkbox" id="otm"${toM ? ' checked' : ''}> Put new items on the master list (untick for this site only)</label>
    <div>${rows.map((r, k) => `<div class="orow" data-k="${k}"><label class="ck"><input type="checkbox" data-f="on"${r.on ? ' checked' : ''}> <span>${esc(r.desc)}${r.itemId ? ` <small>#${esc(r.itemId)}</small>` : ''}${r.crossed ? ' <small>(crossed out on the order)</small>' : ''}</span></label>
      <div class="two2"><input type="number" inputmode="numeric" min="1" data-f="qty" value="${r.qty}" aria-label="Quantity"><select data-f="sel" aria-label="Count under">${opts(r)}</select></div></div>`).join('')}</div>
    <div class="bar" style="margin-top:12px"><button class="btn pri" data-s="apply"${on.length ? '' : ' disabled'}>Add ${on.length} line${on.length === 1 ? '' : 's'} to ${esc(s.name)}</button><button class="btn" data-s="again">Start over</button></div>`;
  });
  panel.onchange = async e => {
    const t = e.target;
    if (t.id === 'of' && t.files && t.files[0]) {
      reading = true; redraw();
      try { load(await orderFromImage(t.files[0])); } catch (err) { toast(String(err && err.message || err)); }
      reading = false; return redraw();
    }
    if (t.name === 'om') mode = t.value;
    if (t.id === 'onotes') notes = t.checked;
    if (t.id === 'otm') toM = t.checked;
    const row = t.closest('[data-k]'); if (!row) return; const r = rows[+row.dataset.k];
    if (t.dataset.f === 'on') { r.on = t.checked; const b = panel.querySelector('[data-s=apply]'); const n = rows.filter(x => x.on).length; b.textContent = `Add ${n} line${n === 1 ? '' : 's'} to ${s.name}`; b.disabled = !n; }
    if (t.dataset.f === 'qty') r.qty = Math.max(1, parseInt(t.value) || 1);
    if (t.dataset.f === 'sel') r.sel = t.value;
  };
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    if (b.dataset.s === 'parse') { load(parseOrderText($('#ot').value)); return redraw(); }
    if (b.dataset.s === 'again') { rows = null; return redraw(); }
    if (b.dataset.s === 'apply') {
      let mAdded = false, n = 0;
      mut(s, () => {
        for (const r of rows) {
          if (!r.on) continue;
          let id = r.sel;
          if (id === 'new') {
            const ex = findMaster(r.newName) || s.extra.find(x => x.name.toLowerCase() === r.newName.toLowerCase());
            if (ex) id = ex.id; else { const it = { id: uid(), name: r.newName }; if (toM) { it.group = r.group; master.items.push(it); mAdded = true; } else s.extra.push(it); id = it.id; }
          }
          if (mode === 'count') s.counts[id] = (s.counts[id] || 0) + r.qty; else s.targets[id] = (s.targets[id] || 0) + r.qty;
          if (notes) s.inotes[id] = (s.inotes[id] ? s.inotes[id] + '\n' : '') + `${r.qty} × ${r.desc}${r.itemId ? ' (#' + r.itemId + ')' : ''}${ticket ? ' · ' + ticket : ''}`;
          n++;
        }
        if (ticket && !s.ticket) s.ticket = ticket;
      }, `Imported ${n} order line${n === 1 ? '' : 's'}`);
      if (mAdded) persist('master');
      return closeSheet();
    }
  };
}

const Ocr = registerPlugin('Ocr');
async function orderFromImage(file) {
  const b64 = await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = () => rej(new Error('Couldn’t open that picture')); r.readAsDataURL(file); });
  let out; try { out = await Ocr.read({ image: b64 }); } catch (e) { throw new Error('Couldn’t read that picture: ' + (e && e.message || e)); }
  return orderFromOcrLines(out);
}

/* ---------- Excel export (shared via Android share sheet) ---------- */
const safe = s => String(s || '').replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim();
const when = t => t ? new Date(t).toLocaleString() : '';
/* ---------- choose what to export ---------- */
const EXTRA_GROUP = 'Only at this site';
const hasData = (s, i) => !!(s.counts[i.id] || s.targets[i.id] || s.inotes[i.id] || (s.units[i.id] || []).length);
function exportOpts() { let o = {}; try { o = JSON.parse(localStorage.getItem('tally.export') || '{}') || {}; } catch (e) { } return { layout: 'category', units: true, notes: true, details: true, zeros: false, ...o }; }
function exportSheet(ids) {
  const all = ids.filter(i => sites[i]); if (!all.length) return toast('No sites to export yet');
  all.forEach(i => fix(sites[i]));
  const opt = exportOpts(), on = new Set(all), off = new Set(), open = new Set();
  const cats = () => {
    const m = new Map(), seen = new Map();
    for (const id of all) if (on.has(id)) for (const i of itemsFor(sites[id])) {
      if (!opt.zeros && !hasData(sites[id], i)) continue;
      const g = i.group || 'Other'; if (!m.has(g)) m.set(g, []);
      let r = seen.get(i.id); if (!r) { r = { id: i.id, name: i.name, n: 0 }; seen.set(i.id, r); m.get(g).push(r); }
      r.n += sites[id].counts[i.id] || 0;
    }
    return [...m].map(([g, items]) => ({ g, items }));
  };
  openSheet(() => {
    const cs = cats(), n = cs.reduce((a, c) => a + c.items.filter(i => !off.has(i.id)).length, 0), ok = n && on.size;
    const chk = (k, label) => `<label class="ck"><input type="checkbox" data-o="${k}"${opt[k] ? ' checked' : ''}> ${label}</label>`;
    panel.innerHTML = head('Export to Excel') +
      (all.length > 1 ? `<h3>Sites</h3><div class="bar"><button class="btn" data-s="sall">All</button><button class="btn" data-s="snone">None</button></div>${all.map(i => `<label class="ck"><input type="checkbox" data-site="${esc(i)}"${on.has(i) ? ' checked' : ''}> <span>${esc(sites[i].name)}</span></label>`).join('')}` : '') +
      `<h3>Tabs in the spreadsheet</h3><div class="radio"><label class="ck"><input type="radio" name="xl" value="category"${opt.layout === 'category' ? ' checked' : ''}> One per category</label><label class="ck"><input type="radio" name="xl" value="site"${opt.layout === 'site' ? ' checked' : ''}> One per site</label></div>
      <h3>Categories</h3><p class="hint" style="margin:2px 0 6px">Untick what you don't want. Tap Items to pick single items.</p><div class="bar"><button class="btn" data-s="call">All</button><button class="btn" data-s="cnone">None</button></div>
      ${cs.map((c, k) => { const picked = c.items.filter(i => !off.has(i.id)).length; return `<div class="orow"><div style="display:flex;align-items:center;gap:8px"><label class="ck" style="flex:1"><input type="checkbox" data-cat="${k}"${picked ? ' checked' : ''}> <span><b>${esc(c.g)}</b> <small>${picked === c.items.length ? c.items.length + ' item' + (c.items.length === 1 ? '' : 's') : picked + ' of ' + c.items.length + ' items'}</small></span></label><button class="btn" data-s="open" data-k="${k}" aria-expanded="${open.has(c.g)}">${open.has(c.g) ? 'Hide' : 'Items'}</button></div>${open.has(c.g) ? `<div style="padding-left:26px">${c.items.map(i => `<label class="ck"><input type="checkbox" data-item="${esc(i.id)}"${off.has(i.id) ? '' : ' checked'}> <span>${esc(i.name)} <small>${i.n}</small></span></label>`).join('')}</div>` : ''}</div>`; }).join('') || '<p class="empty">Nothing counted yet. Turn on “Items at zero” below to export the blank list.</p>'}
      <h3>Include</h3>${chk('units', 'Logged units (asset tags, serials, rooms, ports)')}${chk('notes', 'Item notes')}${chk('details', 'Site details (address, contact, site notes)')}${chk('zeros', 'Items at zero')}
      <button class="btn pri" data-s="go" style="width:100%;margin-top:12px"${ok ? '' : ' disabled'}>${ok ? `Export ${n} item${n === 1 ? '' : 's'}` : 'Nothing picked'}</button>`;
    panel.querySelectorAll('[data-cat]').forEach(b => { const c = cs[+b.dataset.cat], p = c.items.filter(i => !off.has(i.id)).length; b.indeterminate = p > 0 && p < c.items.length; });
  });
  const again = () => { const y = panel.scrollTop; redraw(); panel.scrollTop = y; };
  panel.onchange = e => {
    const t = e.target, d = t.dataset;
    if (t.name === 'xl') opt.layout = t.value;
    if (d.o) opt[d.o] = t.checked;
    if (d.site) t.checked ? on.add(d.site) : on.delete(d.site);
    if (d.item) t.checked ? off.delete(d.item) : off.add(d.item);
    if (d.cat) cats()[+d.cat].items.forEach(i => t.checked ? off.delete(i.id) : off.add(i.id));
    again();
  };
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    switch (b.dataset.s) {
      case 'sall': all.forEach(i => on.add(i)); return again();
      case 'snone': on.clear(); return again();
      case 'call': off.clear(); return again();
      case 'cnone': cats().forEach(c => c.items.forEach(i => off.add(i.id))); return again();
      case 'open': { const g = cats()[+b.dataset.k].g; open.has(g) ? open.delete(g) : open.add(g); return again(); }
      case 'go': {
        try { localStorage.setItem('tally.export', JSON.stringify(opt)); } catch (x) { }
        const pick = all.filter(i => on.has(i)); closeSheet();
        return exportXLSX(pick, { ...opt, off });
      }
    }
  };
}

const UNIT_COLS = [['Type', 'kind'], ['Computer name', 'host'], ['Brand', 'brand'], ['Model', 'model'], ['Asset tag', 'tag'], ['Serial', 'sn'], ['Room / location', 'room'], ['Port / connected to', 'port'], ['IP address', 'ip'], ['MAC address', 'mac'], ['Terminal ID', 'tid'], ['Monitors', 'monOut'], ['Connected printers', 'prnOut'], ['Connected computers', 'pcOut'], ['Peripherals', 'perOut'], ['Operating system', 'os'], ['Memory', 'ram'], ['Storage', 'disk'], ['Screen size', 'size'], ['Connection', 'conn'], ['Toner / label type', 'supply'], ['Battery date', 'batt'], ['Condition', 'cond'], ['Note', 'note']];
const RESERVED = new Set([...UNIT_COLS.map(c => c[0].toLowerCase()), 'site', 'item', 'logged', 'printer name', 'device name', 'count', 'group']);
const SITE_COLS = [['Department / area', 'place'], ['Address', 'addr'], ['City', 'city'], ['County', 'county'], ['State', 'state'], ['ZIP', 'zip'], ['Phone', 'phone'], ['Ticket / project', 'ticket'], ['Contact', 'contact'], ['Date', 'date'], ['Notes', 'notes']];
/* Unit rows as a table, leaving out columns nobody filled in. */
function unitTable(list, withSite) {
  const pr = list.filter(x => isPrinter({ name: x.item })).length, nameCol = !pr ? 'Computer name' : pr === list.length ? 'Printer name' : 'Device name';
  const cols = UNIT_COLS.filter(([, k]) => list.some(x => x.u[k])).map(c => c[1] === 'host' ? [nameCol, 'host'] : c);
  const own = [...new Set(list.flatMap(x => Object.keys(x.u.cf || {}).filter(k => x.u.cf[k])))];
  return [[...(withSite ? ['Site'] : []), 'Item', ...cols.map(c => c[0]), ...own, 'Logged'], ...list.map(x => [...(withSite ? [x.site] : []), x.item, ...cols.map(([, k]) => x.u[k] || ''), ...own.map(k => (x.u.cf || {})[k] || ''), when(x.u.t)])];
}
/* How many of each model were logged. */
function modelTable(us) {
  const m = new Map(); for (const x of us) if (x.u.model || x.u.brand) { const k = JSON.stringify([x.item, x.u.brand || '', x.u.model || '']); m.set(k, (m.get(k) || 0) + 1); }
  return m.size ? [[], ['Logged by model'], ['Item', 'Brand', 'Model', 'Count'], ...[...m].map(([k, n]) => [...JSON.parse(k), n])] : [];
}
function buildWorkbook(ids, opt) {
  const X = XLSX.utils, wb = X.book_new(), used = new Set();
  const sname = n => { const b = String(n).replace(/\//g, '-').replace(/[\[\]:*?\\]/g, '').replace(/^'+|'+$/g, '').trim().slice(0, 28) || 'Sheet'; let k = b, i = 2; while (used.has(k.toLowerCase()) || k.toLowerCase() === 'history') k = b.slice(0, 25) + ' ' + i++; used.add(k.toLowerCase()); return k; };
  const add = (rows, name) => {
    const ws = X.aoa_to_sheet(rows), w = [];
    for (const r of rows) r.forEach((v, c) => { w[c] = Math.min(42, Math.max(w[c] || 9, String(v ?? '').length + 2)); });
    ws['!cols'] = w.map(wch => ({ wch })); X.book_append_sheet(wb, ws, sname(name));
  };
  const names = new Set(), list = ids.map(i => { const s = fix(sites[i]); let l = s.name, n = 2; while (names.has(l.toLowerCase())) l = s.name + ' (' + n++ + ')'; names.add(l.toLowerCase()); return { s, l }; });
  const pick = s => itemsFor(s).filter(i => !opt.off.has(i.id) && (opt.zeros || hasData(s, i)));
  const cnt = (s, i) => s.counts[i.id] || 0, sum = (s, items) => items.reduce((a, i) => a + cnt(s, i), 0);
  const groups = []; for (const { s } of list) for (const i of itemsFor(s)) { const g = i.group || 'Other'; if (!groups.includes(g)) groups.push(g); }
  const used2 = groups.filter(g => list.some(({ s }) => pick(s).some(i => (i.group || 'Other') === g)));
  const inG = (s, g) => pick(s).filter(i => (i.group || 'Other') === g);
  const left = (c, t) => t ? Math.max(0, t - c) : '';
  if (opt.layout === 'category') {
    const det = opt.details ? SITE_COLS : [];
    const rows = [['Site', ...det.map(c => c[0]), ...(opt.details ? ['Status'] : []), ...used2.map(g => g === EXTRA_GROUP ? 'Site extras' : g), 'Total']];
    for (const { s, l } of list) rows.push([l, ...det.map(([, k]) => s[k] || ''), ...(opt.details ? [s.done ? 'Done' : 'Open'] : []), ...used2.map(g => sum(s, inG(s, g))), sum(s, pick(s))]);
    if (list.length > 1) rows.push(['All sites', ...det.map(() => ''), ...(opt.details ? [''] : []), ...used2.map(g => list.reduce((a, { s }) => a + sum(s, inG(s, g)), 0)), list.reduce((a, { s }) => a + sum(s, pick(s)), 0)]);
    add(rows, 'Overview');
    for (const g of used2) {
      const r = [['Category', g], [], ['Site', 'Item', 'Count', 'Target', 'Remaining', ...(opt.notes ? ['Notes'] : [])]], us = []; let tot = 0;
      for (const { s, l } of list) for (const i of inG(s, g)) {
        const c = cnt(s, i), t = s.targets[i.id] || ''; tot += c;
        r.push([l, i.name, c, t, left(c, t), ...(opt.notes ? [s.inotes[i.id] || ''] : [])]);
        for (const u of s.units[i.id] || []) us.push({ site: l, item: i.name, u: unitOut(s, u) });
      }
      r.push([], ['Total', '', tot]);
      if (opt.units && us.length) r.push(...modelTable(us), [], ['Logged units'], ...unitTable(us, true));
      add(r, g === EXTRA_GROUP ? 'Site extras' : g);
    }
    return wb;
  }
  if (list.length > 1) {
    const rows = [['Item', 'Group', ...list.map(x => x.l), 'Total']], done = new Map();
    for (const { s } of list) for (const i of pick(s)) if (!done.has(i.id)) done.set(i.id, i);
    for (const g of used2) for (const i of done.values()) if ((i.group || 'Other') === g) { const cs = list.map(({ s }) => cnt(s, i)); rows.push([i.name, g, ...cs, cs.reduce((a, b) => a + b, 0)]); }
    const ts = list.map(({ s }) => sum(s, pick(s))); rows.push(['Total', '', ...ts, ts.reduce((a, b) => a + b, 0)]);
    add(rows, 'Summary');
  }
  const allU = [];
  for (const { s, l } of list) {
    const items = pick(s), rows = [['Site', l], ['Department / area', opt.details ? s.place || '' : '']], us = [], bt = [];
    if (opt.details) rows.push(...SITE_COLS.slice(1).map(([h, k]) => [h, s[k] || '']), ['Status', s.done ? 'Done' : 'Open']);
    rows.push([], ['Item', 'Group', 'Count', 'Target', 'Remaining', ...(opt.notes ? ['Notes'] : [])]);
    for (const i of items) {
      const c = cnt(s, i), t = s.targets[i.id] || ''; rows.push([i.name, i.group || '', c, t, left(c, t), ...(opt.notes ? [s.inotes[i.id] || ''] : [])]);
      for (const [k, n] of Object.entries(kindCounts(s.units[i.id]))) bt.push([i.name, k, n]);
      for (const u of s.units[i.id] || []) us.push({ site: l, item: i.name, u: unitOut(s, u) });
    }
    rows.push(['Total', '', sum(s, items)]);
    if (opt.units && bt.length) rows.push([], ['Logged by type'], ['Item', 'Type', 'Count'], ...bt);
    if (opt.units && us.length) rows.push(...modelTable(us), [], ['Logged units'], ...unitTable(us, false));
    allU.push(...us); add(rows, l);
  }
  if (opt.units && list.length > 1 && allU.length) add(unitTable(allU, true), 'All logged units');
  return wb;
}
async function exportXLSX(ids, opt) {
  const list = ids.map(i => fix(sites[i])), wb = buildWorkbook(ids, opt);
  const filename = (list.length > 1 ? 'Site tally - ' + list.length + ' sites' : 'Site tally - ' + (safe(list[0].name) || 'site')) + ' - ' + today() + '.xlsx';
  try {
    const data = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    const w = await Filesystem.writeFile({ path: filename, data, directory: Directory.Cache });
    await Share.share({ title: filename, files: [w.uri], dialogTitle: 'Send or save spreadsheet' });
  } catch (e) { if (!/cancel/i.test(String(e && e.message))) toast('Export failed: ' + (e && e.message || e)); }
}


/* ---------- in-app updates (GitHub Releases) ---------- */
const Updater = registerPlugin('Updater');
const REPO = 'ElectricDog/site-tally-android';
let updateInfo = null, myBuild = 0;
async function checkUpdate(manual) {
  try {
    if (!myBuild) { try { myBuild = parseInt((await App.getInfo()).build) || 0; } catch (e) { } }
    const r = await CapacitorHttp.get({ url: `https://api.github.com/repos/${REPO}/releases/latest`, headers: { Accept: 'application/vnd.github+json', 'User-Agent': 'SiteTally' } });
    try { localStorage.setItem('tally.updchk', String(Date.now())); } catch (e) { }
    if (r.status !== 200) { if (manual) toast(r.status === 404 ? 'Can’t see the builds. Is the GitHub repo public?' : 'Couldn’t check for updates (' + r.status + ')'); return; }
    const d = typeof r.data === 'string' ? JSON.parse(r.data) : r.data;
    const n = parseInt(String(d.tag_name || '').replace(/\D/g, '')) || 0;
    const a = (d.assets || []).find(x => /\.apk$/i.test(x.name));
    if (a && n > myBuild) { updateInfo = { n, url: a.browser_download_url, notes: String(d.body || '').trim(), size: a.size }; if (view === 'home') fill(); if (manual) updateSheet(); }
    else { updateInfo = null; if (manual) toast(`You’re on the newest build (${myBuild})`); }
  } catch (e) { if (manual) toast('Couldn’t check for updates. Check your signal.'); }
}
function updateSheet() {
  if (!updateInfo) return checkUpdate(true);
  let state = 'ready', pct = 0, err = '';
  openSheet(() => {
    const u = updateInfo;
    panel.innerHTML = head('Update to build ' + u.n) + `<p class="hint" style="margin-top:0">You have build ${myBuild || '?'}. ${u.size ? Math.round(u.size / 1048576) + ' MB download.' : ''}</p>
    ${u.notes ? `<h3>What’s new</h3><p style="white-space:pre-wrap;margin:4px 0 12px">${esc(u.notes)}</p>` : ''}
    ${state === 'perm' ? `<p class="hint">Android needs your OK to let Site Tally install its own updates. Tap below, turn on “Allow from this source”, then come back and tap Install again.</p><button class="btn" data-s="perm" style="width:100%;margin-bottom:8px">Open the setting</button>` : ''}
    ${state === 'dl' ? `<div class="prog"><i style="width:${pct}%"></i></div><p class="hint">Downloading… ${pct}%</p>` : ''}
    ${state === 'done' ? `<p class="hint">Android’s installer should be open. Tap Update there. Your sites are safe: they’re in your Google account and on this phone.</p>` : ''}
    ${err ? `<p class="hint" style="color:var(--ac)">${esc(err)}</p>` : ''}
    <button class="btn pri" data-s="go" style="width:100%"${state === 'dl' ? ' disabled' : ''}>${state === 'done' ? 'Open the installer again' : 'Install update'}</button>`;
  });
  panel.onchange = null;
  panel.onclick = async e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    if (b.dataset.s === 'perm') return Updater.openInstallSettings();
    if (b.dataset.s !== 'go') return;
    err = '';
    const ok = await Updater.canInstall().then(r => r.allowed).catch(() => true);
    if (!ok) { state = 'perm'; return redraw(); }
    state = 'dl'; pct = 0; redraw();
    const h = await Updater.addListener('progress', p => { pct = p.pct; const bar = panel.querySelector('.prog i'), t = panel.querySelector('.prog + .hint'); if (bar) bar.style.width = pct + '%'; if (t) t.textContent = `Downloading… ${pct}%`; });
    try { await Updater.downloadAndInstall({ url: updateInfo.url }); state = 'done'; }
    catch (x) { state = 'ready'; err = 'Update failed: ' + (x && x.message || x); }
    h.remove(); redraw();
  };
}
App.addListener('resume', () => { if (redraw && panel.querySelector('[data-s=perm]')) Updater.canInstall().then(r => { if (r.allowed) toast('Allowed. Tap Install update.'); }); });

/* ---------- back button ---------- */
App.addListener('backButton', () => {
  if (!sheet.hidden) { if (canLeave()) closeSheet(); return; }
  if (view === 'site' || view === 'master') { view = 'home'; cur = null; return render(true); }
  App.minimizeApp();
});

/* ---------- start ---------- */
(async () => {
  loadLocal();
  App.getInfo().then(i => { myBuild = parseInt(i.build) || 0; }).catch(() => { });
  setTimeout(() => { let last = 0; try { last = +localStorage.getItem('tally.updchk') || 0; } catch (e) { } if (Date.now() - last > 4 * 3600e3) checkUpdate(false); }, 3000);
  try { const r = await FirebaseAuthentication.getCurrentUser(); user = r.user; } catch (e) { user = null; }
  if (user) { view = 'home'; render(true); startSync(); }
  else if (localOnly) { if (migrateMaster()) persist('master'); view = 'home'; mode = 'local'; render(true); }
  else { view = 'login'; render(true); }
})();
