import { CapacitorHttp, Capacitor } from '@capacitor/core';
import { FirebaseAuthentication } from '@capacitor-firebase/authentication';
import { FirebaseFirestore } from '@capacitor-firebase/firestore';
import { Geolocation } from '@capacitor/geolocation';
import { Filesystem, Directory } from '@capacitor/filesystem';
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
  const done = () => {
    if (!(gotM && gotS) || ready) return;
    ready = true; setMode('sync');
    if (mergeOnSync) { mergeOnSync = false; for (const id of Object.keys(sites)) dirty['site:' + id] = true; saveLocal(); }
    Object.keys(dirty).forEach(k => { if (dirty[k]) flush(k); });
  };
  listeners.push(await FirebaseFirestore.addDocumentSnapshotListener({ reference: base() + '/app/master' }, (ev, err) => {
    if (err || !ev) { setMode('error'); return; }
    const s = ev.snapshot, fc = s.metadata && s.metadata.fromCache;
    if (s.data && !dirty.master && !busy.master) { master = { items: s.data.items || [], ...(s.data.rules ? { rules: s.data.rules } : {}), ...(s.data.presets ? { presets: s.data.presets } : {}) }; saveLocal(); render(); }
    if (!s.data && !fc && !gotM) dirty.master = true; // first time: upload this phone's list
    if (!fc || s.data) { gotM = true; done(); }
  }));
  listeners.push(await FirebaseFirestore.addCollectionSnapshotListener({ reference: base() + '/sites' }, (ev, err) => {
    if (err || !ev) { setMode('error'); return; }
    const seen = new Set();
    for (const s of ev.snapshots) { if (!s.data) continue; const id = s.data.id || s.id; seen.add(id); const k = 'site:' + id; if (!dirty[k] && !busy[k]) sites[id] = s.data; }
    const fc = ev.snapshots.some(s => s.metadata && s.metadata.fromCache);
    if (!fc && !mergeOnSync) for (const id of Object.keys(sites)) if (!seen.has(id) && !dirty['site:' + id] && !busy['site:' + id]) delete sites[id];
    if (!fc) { gotS = true; done(); }
    if (view === 'site' && !sites[cur]) view = 'home';
    saveLocal(); render();
  }));
  setTimeout(() => { if (!ready) setMode('error'); }, 12000);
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
function mut(s, fn, msg) { undo.push({ id: s.id, data: clone(s) }); if (undo.length > 40) undo.shift(); fn(); s.updated = Date.now(); persist('site:' + s.id); if (msg) toast(msg, true); }
let tt;
function toast(msg, canUndo) { $('#tmsg').textContent = msg; $('#tundo').hidden = !canUndo; $('#toast').hidden = false; clearTimeout(tt); tt = setTimeout(() => $('#toast').hidden = true, 4500); }
$('#tundo').onclick = () => { const u = undo.pop(); if (!u) return; sites[u.id] = u.data; persist('site:' + u.id); $('#toast').hidden = true; render(true); if (!sheet.hidden && redraw) redraw(); };

/* ---------- views ---------- */
function render(force) {
  const ae = document.activeElement;
  if (!force && ae && ae.id !== 'q' && app.contains(ae) && ae.matches('input,textarea,select')) { pendingRender = true; return; }
  const key = view + ':' + cur;
  if (shown !== key) { shown = key; q = ''; shell(); }
  fill(); setMode(mode);
}
app.addEventListener('focusout', () => { if (pendingRender) { pendingRender = false; setTimeout(render, 0); } });

function shell() {
  if (view === 'login') {
    app.innerHTML = `<div class="login"><div class="logo">||||</div><h1>Site Tally</h1><p class="hint">Count equipment at every site. Sign in with Google to sync your sites and master list between devices.</p>
    <button class="btn pri" data-a="signin">Sign in with Google</button><button class="btn" data-a="localonly">Use without signing in</button></div>`;
    return;
  }
  if (view === 'home') app.innerHTML = `<div class="top"><h1>Site Tally</h1><span id="mode"></span><button class="ib" data-a="home-menu" aria-label="Menu">⋯</button></div>
  <div class="bar"><button class="btn pri" data-a="new-site">+ New site</button><button class="btn" data-a="go-master" id="mbtn">Master list</button><button class="btn" data-a="export-all">Export all to Excel</button></div>
  <div class="tools"><input id="q" type="search" placeholder="Search sites" aria-label="Search sites"></div><div id="list"></div>
  <p class="hint">Each site gets every item on your master list, plus any extra items you add just for that site. Tap an item name to log asset tags, serials and notes.</p>`;
  else if (view === 'site') app.innerHTML = `<div class="top"><button class="ib" data-a="go-home" aria-label="Back to sites">‹</button><h1 id="sname"></h1><button class="ib" data-a="site-menu" aria-label="Site options">⋯</button></div>
  <div id="smeta" class="hint" style="margin-top:0"></div><div class="sum" id="sum"></div>
  <div class="tools"><input id="q" type="search" placeholder="Find an item" aria-label="Find an item"><button class="btn tg" data-a="toggle-zero" id="hz">Hide zeros</button></div>
  <div id="list"></div>
  <div class="bar" style="margin-top:16px"><button class="btn pri" data-a="paste">Paste computer names</button><button class="btn" data-a="add-extra">+ Extra item for this site</button><button class="btn" data-a="add-master">+ Add to master list</button><button class="btn pri" data-a="export-site">Export site to Excel</button></div><span id="mode" hidden></span>`;
  else app.innerHTML = `<div class="top"><button class="ib" data-a="go-home" aria-label="Back to sites">‹</button><h1>Master list</h1><span id="mode"></span></div>
  <p class="hint" style="margin-top:0">These items show up in every site. Rename, regroup or reorder them here; counts already taken stay with their sites.</p>
  <div class="bar"><button class="btn pri" data-a="presets">Add from presets</button><button class="btn" data-a="preset-new">Make a preset</button></div>
  <form class="addrow" id="mform"><input id="mname" placeholder="New item, e.g. Projectors" aria-label="New item name" required><input id="mgroup" placeholder="Group" list="groups" aria-label="Group" style="max-width:38%"><button class="btn pri">Add</button></form>
  <datalist id="groups"></datalist><div id="list" class="list"></div>
  <h2 style="font-size:24px;margin:30px 0 4px">Computer name rules</h2>
  <p class="hint" style="margin-top:4px">When you paste computer names into a site, each name is checked against these rules from top to bottom. The first match sets its type and which item it counts under. Names that match nothing go under Desktop computers.</p>
  <div id="rules" class="list"></div><div class="bar" style="margin-top:10px"><button class="btn" data-a="r-add">+ Add rule</button></div>`;
  const qi = $('#q'); if (qi) qi.oninput = () => { q = qi.value.trim().toLowerCase(); fill(); };
}

function fill() {
  const L = $('#list'); if (!L) return;
  if (view === 'home') {
    $('#mbtn').textContent = `Master list (${master.items.length})`;
    const arr = Object.values(sites).map(fix).filter(s => !q || [s.name, s.place, s.ticket, s.addr, s.city].join(' ').toLowerCase().includes(q)).sort((a, b) => (a.done - b.done) || (b.updated || 0) - (a.updated || 0));
    L.innerHTML = arr.length ? arr.map(s => `<button class="card" data-a="open-site" data-id="${esc(s.id)}"><h2><span>${esc(s.name)}${s.done ? '<span class="chip">Done</span>' : ''}</span><b>${totalOf(s)}</b></h2><p>${[s.place, cityLine(s), s.ticket && ('#' + s.ticket), s.date].filter(Boolean).map(esc).join(' · ') || 'No details yet'}${unitsOf(s) ? ' · ' + unitsOf(s) + ' units logged' : ''}</p></button>`).join('') : `<div class="empty">${q ? 'No sites match that search.' : 'No sites yet. Tap “New site” to start a tally for a hospital, building or floor.'}</div>`;
  } else if (view === 'site') {
    const s = sites[cur]; if (!s) { view = 'home'; return render(true); } fix(s);
    $('#sname').textContent = s.name;
    $('#smeta').textContent = [s.place, [s.addr, cityLine(s), s.zip].filter(Boolean).join(', '), s.ticket && ('Ticket ' + s.ticket), s.date, s.done && 'Marked done'].filter(Boolean).join(' · ');
    const items = itemsFor(s), tot = totalOf(s), kinds = items.filter(i => s.counts[i.id]).length;
    $('#sum').innerHTML = `<div><b>${tot}</b><span>total tallied</span></div><div><b>${kinds}</b><span>kinds of item</span></div><div><b>${unitsOf(s)}</b><span>units logged</span></div>`;
    $('#hz').setAttribute('aria-pressed', hideZero);
    const groups = [], by = {};
    for (const i of items) { const c = s.counts[i.id] || 0; if (q && !i.name.toLowerCase().includes(q)) continue; if (hideZero && !c) continue; const g = i.group || 'Other'; if (!by[g]) { by[g] = []; groups.push(g); } by[g].push(i); }
    L.innerHTML = groups.length ? groups.map(g => `<div class="grp"><span>${esc(g)}</span><span>${by[g].reduce((a, i) => a + (s.counts[i.id] || 0), 0)}</span></div><div class="list">${by[g].map(i => rowHTML(s, i)).join('')}</div>`).join('') : `<div class="empty">${q || hideZero ? 'Nothing to show with this filter.' : 'Your master list is empty. Add items to start tallying.'}</div>`;
  } else if (view === 'master') {
    const gs = [...new Set(master.items.map(i => i.group).filter(Boolean))];
    $('#groups').innerHTML = gs.map(g => `<option value="${esc(g)}">`).join('');
    L.innerHTML = master.items.length ? master.items.map(i => `<div class="mrow" data-id="${esc(i.id)}"><input class="mn" value="${esc(i.name)}" aria-label="Item name"><input class="mg" value="${esc(i.group || '')}" list="groups" placeholder="Group" aria-label="Group"><button data-a="m-up" aria-label="Move up">↑</button><button data-a="m-down" aria-label="Move down">↓</button><button class="del" data-a="m-del" aria-label="Delete item">✕</button></div>`).join('') : '<div class="empty">No items yet. Add your first one above.</div>';
    const opts = master.items.map(i => `<option value="${esc(i.id)}">${esc(i.name)}</option>`).join('');
    $('#rules').innerHTML = rules().map(r => `<div class="rrow" data-r="${esc(r.id)}"><select class="rh" aria-label="Match">${[['starts', 'Starts with'], ['contains', 'Contains'], ['ends', 'Ends with']].map(([v, l]) => `<option value="${v}"${r.how === v ? ' selected' : ''}>${l}</option>`).join('')}</select><input class="rt" value="${esc(r.text)}" placeholder="Text, e.g. E" aria-label="Text to match"><input class="ry" value="${esc(r.type)}" placeholder="Type, e.g. Clinical" aria-label="Type"><select class="ri" aria-label="Count under">${opts.replace(`value="${esc(r.item)}"`, `value="${esc(r.item)}" selected`)}</select><button data-a="r-up" aria-label="Move rule up">↑ Move up</button><button class="del" data-a="r-del">Delete rule</button></div>`).join('') || '<div class="empty">No rules. Pasted names all go under Desktop computers.</div>';
    $('#mform').onsubmit = e => { e.preventDefault(); const n = $('#mname').value.trim(); if (!n) return; master.items.push({ id: uid(), name: n, group: $('#mgroup').value.trim() || 'Other' }); persist('master'); $('#mname').value = ''; fill(); $('#mname').focus(); };
  }
}
function rowHTML(s, i) {
  const c = s.counts[i.id] || 0, t = s.targets[i.id], u = (s.units[i.id] || []).length, n = s.inotes[i.id];
  const kl = kindsLine(s.units[i.id]);
  const meta = [t ? `<span class="${c >= t ? 'met' : ''}">${c} of ${t}</span>` : '', kl || (u ? u + ' logged' : ''), n ? 'has note' : ''].filter(Boolean).join(' · ');
  return `<div class="row${c ? ' on' : ''}" data-id="${esc(i.id)}"><button class="nm" data-a="item">${esc(i.name)}${meta ? `<small>${meta}</small>` : ''}</button><button class="st" data-a="dec" aria-label="Remove one ${esc(i.name)}">−</button><output class="ct">${c}</output><button class="st pl" data-a="inc" aria-label="Add one ${esc(i.name)}">+</button></div>`;
}

/* ---------- main actions ---------- */
app.addEventListener('click', e => {
  const b = e.target.closest('[data-a]'); if (!b) return;
  const a = b.dataset.a, row = b.closest('[data-id]'), id = row && row.dataset.id;
  const s = cur && sites[cur];
  switch (a) {
    case 'signin': return signIn();
    case 'localonly': localOnly = true; saveLocal(); view = 'home'; setMode('local'); return render(true);
    case 'home-menu': return homeMenu();
    case 'new-site': return siteForm();
    case 'open-site': cur = id; view = 'site'; return render(true);
    case 'go-home': view = 'home'; cur = null; return render(true);
    case 'go-master': view = 'master'; return render(true);
    case 'export-all': return exportXLSX(Object.keys(sites));
    case 'export-site': return exportXLSX([cur]);
    case 'site-menu': return siteMenu();
    case 'toggle-zero': hideZero = !hideZero; saveLocal(); return fill();
    case 'add-extra': return addItemForm(true);
    case 'add-master': return addItemForm(false);
    case 'inc': case 'dec': {
      const d = a === 'inc' ? 1 : -1, c = s.counts[id] || 0; if (d < 0 && !c) return;
      mut(s, () => { s.counts[id] = c + d; if (!s.counts[id]) delete s.counts[id]; });
      try { navigator.vibrate && navigator.vibrate(12); } catch (_) { }
      return fill();
    }
    case 'item': return itemSheet(id);
    case 'paste': return pasteSheet();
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
let redraw = null;
function openSheet(draw) { redraw = draw; draw(); sheet.hidden = false; }
function closeSheet() { presetPick = ''; sheet.hidden = true; redraw = null; panel.innerHTML = ''; panel.onclick = panel.onchange = null; render(true); }
sheet.addEventListener('click', e => { if (e.target.closest('[data-close]')) closeSheet(); });
const head = t => `<div class="sh"><h2>${esc(t)}</h2><button class="x" data-close aria-label="Close">×</button></div>`;

function homeMenu() {
  openSheet(() => {
    panel.innerHTML = head('Menu') + `<p class="hint" style="margin-top:0">${user ? 'Signed in as ' + esc(user.email || user.displayName) + '. Sites sync to your Google account.' : 'Not signed in. Everything is saved on this phone only.'}</p><div class="menu">
    ${user ? '<button data-s="out">Sign out</button>' : '<button data-s="in">Sign in with Google to sync</button>'}
    <button data-s="import">Import a backup from the web version</button>
    <button data-s="backup">Share a backup of everything</button></div>`;
  });
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    switch (b.dataset.s) {
      case 'out': closeSheet(); return signOut();
      case 'in': closeSheet(); return signIn();
      case 'backup': return Share.share({ title: 'Site Tally backup', text: JSON.stringify({ app: 'site-tally', master, sites }) }).catch(() => { });
      case 'import': return importSheet();
    }
  };
}
function importSheet() {
  openSheet(() => {
    panel.innerHTML = head('Import backup') + `<p class="hint" style="margin-top:0">In the web version, open the menu, tap “Copy backup”, then paste it here. Sites are added or updated; new master list items are added. Nothing is deleted.</p>
    <textarea id="imp" rows="8" placeholder="Paste backup here"></textarea><button class="btn pri" data-s="go" style="width:100%;margin-top:10px">Import</button>`;
  });
  panel.onclick = e => {
    if (!e.target.closest('[data-s=go]')) return;
    let d; try { d = JSON.parse($('#imp').value); } catch (_) { return toast('That doesn’t look like a backup'); }
    if (!d || !d.sites) return toast('That doesn’t look like a backup');
    let n = 0;
    for (const s of Object.values(d.sites)) { if (!s || !s.id || !s.name) continue; sites[s.id] = fix(s); persist('site:' + s.id); n++; }
    const have = new Set(master.items.map(i => i.id)), names = new Set(master.items.map(i => i.name.toLowerCase()));
    for (const i of (d.master && d.master.items) || []) if (!have.has(i.id) && !names.has(String(i.name).toLowerCase())) master.items.push(i);
    persist('master'); closeSheet(); toast(`Imported ${n} site${n === 1 ? '' : 's'}`);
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
  setTimeout(() => { if (!edit) $('#f_name').focus(); }, 50);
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
      case 'preset': return applyPresetSheet();
      case 'savepreset': return presetEditor(true);
      case 'dup': { const id = uid(), n = fix(clone(s)); Object.assign(n, { id, name: s.name + ' (copy)', counts: {}, units: {}, inotes: {}, done: false, date: today(), created: Date.now(), updated: Date.now() }); sites[id] = n; persist('site:' + id); cur = id; closeSheet(); return toast('Duplicated. You are now in the copy.'); }
      case 'done': mut(s, () => s.done = !s.done, s.done ? 'Reopened' : 'Marked done'); return closeSheet();
      case 'text': return Share.share({ title: s.name, text: textOf(s) }).catch(() => { });
      case 'xl': closeSheet(); return exportXLSX([cur]);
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
    setTimeout(() => $('#a_n').focus(), 50);
  });
}


/* ---------- presets ---------- */
const PRESETS = [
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

function pasteSheet() {
  const s = fix(sites[cur]); let rows = null, txt = '', room = '', plus = true;
  const nameOf = id => (itemsFor(s).find(i => i.id === id) || {}).name || 'Unknown item';
  const ruleText = rules().filter(r => r.text).map(r => `${r.how === 'contains' ? 'contains' : r.how === 'ends' ? 'ends with' : 'starts with'} ${r.text} → ${r.type || nameOf(r.item)}`).join(', ');
  openSheet(() => {
    if (!rows) {
      panel.innerHTML = head('Paste computer names') + `<p class="hint" style="margin-top:0">Paste computer names: one per line, or separated by spaces or commas. Each one becomes a logged unit. Rules: ${esc(ruleText) || 'none'}. You can change the rules on the Master list screen.</p>
      <textarea id="pt" rows="9" placeholder="S263311301&#10;E263311301" autocapitalize="characters">${esc(txt)}</textarea>
      <button class="btn pri" data-s="prev" style="width:100%;margin-top:10px">Preview</button>`;
      return;
    }
    const ok = rows.filter(r => !r.dup), by = {};
    for (const r of ok) { const k = (r.type || 'No type') + ' → ' + nameOf(r.item); by[k] = (by[k] || 0) + 1; }
    panel.innerHTML = head('Check before adding') + `<div class="sum" style="grid-template-columns:repeat(auto-fit,minmax(110px,1fr))">${Object.entries(by).map(([k, n]) => `<div><b>${n}</b><span>${esc(k)}</span></div>`).join('') || '<div><b>0</b><span>new names</span></div>'}</div>
      <label>Room / location for all of these (optional)<input id="pr" value="${esc(room)}"></label>
      <label class="ck"><input type="checkbox" id="pp"${plus ? ' checked' : ''}> Also add each one to the tally</label>
      <div class="bar"><button class="btn pri" data-s="add"${ok.length ? '' : ' disabled'}>Add ${ok.length} unit${ok.length === 1 ? '' : 's'}</button><button class="btn" data-s="back">Back</button></div>
      <ul class="units">${rows.map(r => `<li><div><b>${esc(r.name)}</b><span>${r.dup ? 'Already logged at this site, will skip' : esc([r.type || 'No type', nameOf(r.item)].join(' · '))}</span></div></li>`).join('')}</ul>`;
  });
  setTimeout(() => { const t = $('#pt'); if (t) t.focus(); }, 50);
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return;
    if (b.dataset.s === 'prev') {
      txt = $('#pt').value;
      const seen = new Set(), have = new Set(), ids = new Set(itemsFor(s).map(i => i.id));
      for (const list of Object.values(s.units)) for (const u of list) if (u.host) have.add(u.host.toUpperCase());
      rows = [];
      for (const tok of txt.split(/[\s,;]+/)) {
        const name = tok.trim().replace(/^["']|["']$/g, '').toUpperCase(); if (!name || seen.has(name)) continue; seen.add(name);
        rows.push({ name, ...classify(name, ids), dup: have.has(name) });
      }
      if (!rows.length) { rows = null; return toast('Paste at least one computer name'); }
      return redraw();
    }
    if (b.dataset.s === 'back') { room = $('#pr').value; plus = $('#pp').checked; rows = null; return redraw(); }
    if (b.dataset.s === 'add') {
      room = $('#pr').value.trim(); plus = $('#pp').checked;
      const ok = rows.filter(r => !r.dup), t0 = Date.now();
      mut(s, () => ok.forEach((r, k) => { (s.units[r.item] = s.units[r.item] || []).push({ id: uid() + k, host: r.name, kind: r.type, room, t: t0 + k }); if (plus) s.counts[r.item] = (s.counts[r.item] || 0) + 1; }), `Added ${ok.length} computer${ok.length === 1 ? '' : 's'}`);
      return closeSheet();
    }
  };
}

function itemSheet(id) {
  const s = fix(sites[cur]); let editing = null;
  const it = () => itemsFor(s).find(i => i.id === id);
  if (!it()) return;
  openSheet(() => {
    const i = it(); if (!i) return closeSheet();
    const c = s.counts[id] || 0, t = s.targets[id] ?? '', u = s.units[id] || [], ed = editing && u.find(x => x.id === editing) || {};
    panel.innerHTML = head(i.name) + `<div class="big"><button data-s="dec" aria-label="Remove one">−</button><output>${c}</output><button data-s="inc" class="pl" aria-label="Add one">+</button></div>
    <div class="two"><label>Exact count<input id="i_c" type="number" inputmode="numeric" min="0" value="${c}"></label><label>Target / expected<input id="i_t" type="number" inputmode="numeric" min="0" value="${esc(t)}" placeholder="Optional"></label></div>
    <label>Notes for this item at this site<textarea id="i_n" rows="2" placeholder="e.g. 3 in storage, 2 need new power bricks">${esc(s.inotes[id])}</textarea></label>
    <h3>${editing ? 'Edit unit' : 'Log a unit'}</h3>
    <form id="uf"><div class="two"><label>Asset tag<input id="u_tag" value="${esc(ed.tag)}" autocomplete="off"></label><label>Serial number<input id="u_sn" value="${esc(ed.sn)}" autocomplete="off"></label>
    <label>Computer name<input id="u_host" value="${esc(ed.host)}" autocomplete="off" autocapitalize="characters"></label><label>Room / location<input id="u_room" value="${esc(ed.room)}"></label></div>
    <div class="two"><label>Type<input id="u_kind" value="${esc(ed.kind)}" list="kinds" placeholder="e.g. Clinical"></label><label>Unit note<input id="u_note" value="${esc(ed.note)}" placeholder="Condition, model…"></label></div><datalist id="kinds">${[...new Set(rules().map(r => r.type).filter(Boolean))].map(k => `<option value="${esc(k)}">`).join('')}</datalist>
    ${editing ? '' : '<label class="ck"><input type="checkbox" id="u_plus" checked> Also add 1 to the tally</label>'}
    <div class="bar"><button class="btn pri">${editing ? 'Save unit' : 'Log unit'}</button>${editing ? '<button type="button" class="btn" data-s="ucancel">Cancel</button>' : ''}</div></form>
    <ul class="units">${u.slice().reverse().map(x => `<li data-u="${esc(x.id)}"><div><b>${esc(x.host || x.tag || x.sn || 'Unit')}</b><span>${[x.kind, x.host && x.tag && 'Tag ' + x.tag, x.sn && 'SN ' + x.sn, x.room, x.note].filter(Boolean).map(esc).join(' · ') || 'No details'}</span></div><button data-s="uedit">Edit</button><button data-s="udel" aria-label="Delete unit">✕</button></li>`).join('')}</ul>
    ${i.x ? `<h3>Extra item</h3><label>Name<input id="x_n" value="${esc(i.name)}"></label><div class="bar"><button class="btn" data-s="promote">Move to master list</button><button class="btn" data-s="xdel" style="color:var(--ac)">Remove from this site</button></div>` : ''}`;
    $('#uf').onsubmit = e => {
      e.preventDefault(); const v = k => $('#u_' + k).value.trim(); const rec = { tag: v('tag'), sn: v('sn'), host: v('host'), room: v('room'), note: v('note'), kind: v('kind') };
      if (!Object.values(rec).some(Boolean)) return $('#u_tag').focus();
      if (editing) { mut(s, () => Object.assign(s.units[id].find(x => x.id === editing), rec)); editing = null; redraw(); }
      else { const plus = $('#u_plus').checked; mut(s, () => { (s.units[id] = s.units[id] || []).push({ id: uid(), ...rec, t: Date.now() }); if (plus) s.counts[id] = (s.counts[id] || 0) + 1; }, 'Unit logged' + (plus ? ', tally +1' : '')); redraw(); $('#u_tag').focus(); }
    };
  });
  panel.onclick = e => {
    const b = e.target.closest('[data-s]'); if (!b) return; const li = b.closest('[data-u]'), uu = li && li.dataset.u;
    switch (b.dataset.s) {
      case 'inc': mut(s, () => s.counts[id] = (s.counts[id] || 0) + 1); return redraw();
      case 'dec': if (s.counts[id]) mut(s, () => { s.counts[id]--; if (!s.counts[id]) delete s.counts[id]; }); return redraw();
      case 'uedit': editing = uu; redraw(); return $('#u_tag').focus();
      case 'ucancel': editing = null; return redraw();
      case 'udel': mut(s, () => s.units[id] = s.units[id].filter(x => x.id !== uu), 'Unit removed (tally unchanged)'); return redraw();
      case 'promote': { const i = it(); mut(s, () => s.extra = s.extra.filter(x => x.id !== id)); master.items.push({ id, name: i.name, group: 'Other' }); persist('master'); toast(`“${i.name}” is now on the master list`); return closeSheet(); }
      case 'xdel': { const i = it(); mut(s, () => { s.extra = s.extra.filter(x => x.id !== id); delete s.counts[id]; delete s.units[id]; delete s.targets[id]; delete s.inotes[id]; }, `Removed “${i.name}”`); return closeSheet(); }
    }
  };
  panel.onchange = e => {
    const t = e.target;
    if (t.id === 'i_c') { const n = Math.max(0, parseInt(t.value) || 0); mut(s, () => { if (n) s.counts[id] = n; else delete s.counts[id]; }); redraw(); }
    if (t.id === 'i_t') { const n = parseInt(t.value); mut(s, () => { if (n > 0) s.targets[id] = n; else delete s.targets[id]; }); }
    if (t.id === 'i_n') { const v = t.value.trim(); mut(s, () => { if (v) s.inotes[id] = v; else delete s.inotes[id]; }); }
    if (t.id === 'x_n') { const v = t.value.trim(); if (v) mut(s, () => s.extra.find(x => x.id === id).name = v); redraw(); }
  };
}

/* ---------- Excel export (shared via Android share sheet) ---------- */
const safe = s => String(s || '').replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim();
const when = t => t ? new Date(t).toLocaleString() : '';
async function exportXLSX(ids) {
  ids = ids.filter(i => sites[i]); if (!ids.length) return toast('No sites to export yet');
  const X = XLSX.utils, wb = X.book_new(), used = new Set();
  const sname = n => { let b = String(n).replace(/[\[\]:*?\/\\]/g, '').slice(0, 28) || 'Site', k = b, i = 2; while (used.has(k.toLowerCase())) k = b.slice(0, 25) + ' ' + i++; used.add(k.toLowerCase()); return k; };
  const add = (rows, name, w) => { const ws = X.aoa_to_sheet(rows); ws['!cols'] = w.map(x => ({ wch: x })); X.book_append_sheet(wb, ws, sname(name)); };
  const list = ids.map(i => fix(sites[i]));
  if (list.length > 1) {
    const rows = [['Item', 'Group', ...list.map(s => s.name), 'Total']];
    for (const i of master.items) { const cs = list.map(s => s.counts[i.id] || 0); rows.push([i.name, i.group || '', ...cs, cs.reduce((a, b) => a + b, 0)]); }
    list.forEach((s, k) => s.extra.forEach(i => { const cs = list.map((_, j) => j === k ? (s.counts[i.id] || 0) : ''); rows.push([i.name, 'Only at ' + s.name, ...cs, s.counts[i.id] || 0]); }));
    const tots = list.map(totalOf); rows.push(['Total', '', ...tots, tots.reduce((a, b) => a + b, 0)]);
    add(rows, 'Summary', [28, 16, ...list.map(() => 14), 10]);
    add([['Site', 'Department / area', 'Address', 'City', 'County', 'State', 'ZIP', 'Phone', 'Contact', 'Ticket', 'Date', 'Status', 'Total', 'Notes'], ...list.map(s => [s.name, s.place || '', s.addr || '', s.city || '', s.county || '', s.state || '', s.zip || '', s.phone || '', s.contact || '', s.ticket || '', s.date || '', s.done ? 'Done' : 'Open', totalOf(s), s.notes || ''])], 'Sites', [26, 16, 24, 14, 14, 12, 8, 14, 16, 12, 11, 8, 7, 30]);
  }
  const allU = [['Site', 'Item', 'Type', 'Computer name', 'Asset tag', 'Serial', 'Room / location', 'Note', 'Logged']];
  for (const s of list) {
    const rows = [['Site', s.name], ['Department / area', s.place || ''], ['Address', s.addr || ''], ['City', s.city || ''], ['County', s.county || ''], ['State', s.state || ''], ['ZIP', s.zip || ''], ['Phone', s.phone || ''], ['Ticket / project', s.ticket || ''], ['Contact', s.contact || ''], ['Date', s.date || ''], ['Status', s.done ? 'Done' : 'Open'], ['Notes', s.notes || ''], [], ['Item', 'Group', 'Count', 'Target', 'Remaining', 'Notes']];
    for (const i of itemsFor(s)) { const c = s.counts[i.id] || 0, t = s.targets[i.id] || '', n = s.inotes[i.id] || ''; if (c || t || n) rows.push([i.name, i.group || '', c, t, t ? Math.max(0, t - c) : '', n]); }
    rows.push(['Total', '', totalOf(s)]);
    const bt = []; for (const i of itemsFor(s)) for (const [k, n] of Object.entries(kindCounts(s.units[i.id]))) bt.push([i.name, k, n]);
    if (bt.length) rows.push([], ['Logged by type'], ['Item', 'Type', 'Count'], ...bt);
    const us = []; for (const i of itemsFor(s)) for (const u of s.units[i.id] || []) { us.push([i.name, u.kind || '', u.host || '', u.tag || '', u.sn || '', u.room || '', u.note || '', when(u.t)]); allU.push([s.name, ...us[us.length - 1]]); }
    if (us.length) rows.push([], ['Logged units'], ['Item', 'Type', 'Computer name', 'Asset tag', 'Serial', 'Room / location', 'Note', 'Logged'], ...us);
    add(rows, s.name, [26, 18, 16, 16, 18, 30, 20]);
  }
  if (list.length > 1 && allU.length > 1) add(allU, 'All logged units', [22, 22, 12, 18, 16, 16, 18, 30, 20]);
  const filename = (list.length > 1 ? 'Site tally - all sites' : 'Site tally - ' + (safe(list[0].name) || 'site')) + ' - ' + today() + '.xlsx';
  try {
    const data = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    const w = await Filesystem.writeFile({ path: filename, data, directory: Directory.Cache });
    await Share.share({ title: filename, files: [w.uri], dialogTitle: 'Send or save spreadsheet' });
  } catch (e) { if (!/cancel/i.test(String(e && e.message))) toast('Export failed: ' + (e && e.message || e)); }
}

/* ---------- back button ---------- */
App.addListener('backButton', () => {
  if (!sheet.hidden) return closeSheet();
  if (view === 'site' || view === 'master') { view = 'home'; cur = null; return render(true); }
  App.minimizeApp();
});

/* ---------- start ---------- */
(async () => {
  loadLocal();
  try { const r = await FirebaseAuthentication.getCurrentUser(); user = r.user; } catch (e) { user = null; }
  if (user) { view = 'home'; render(true); startSync(); }
  else if (localOnly) { view = 'home'; mode = 'local'; render(true); }
  else { view = 'login'; render(true); }
})();
