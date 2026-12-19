{
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const VIEWS = ['saisie', 'interventions', 'journal', 'tableau', 'rapports', 'parametres'];
const LIBS = { ppt: ['vendor/pptxgen.bundle.js', 'PptxGenJS'], xls: ['vendor/xlsx.mini.min.js', 'XLSX'], zip: ['vendor/pptxgen.bundle.js', 'JSZip'] };
const LS = 'suiviTechnique.demo.v1', Y0 = 2025;
const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation', XLSXT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/* ---------- configuration ---------- */
const CFG = window.SUIVI_CONFIG || {};
const FBC = CFG.firebase && CFG.firebase.apiKey && CFG.firebase.projectId && window.FB ? CFG.firebase : null;
/* agents type an identifiant (k.chakor); Firebase needs an e-mail: this reserved domain never receives mail */
const LOGIN_DOMAIN = 'suivi-imacab.example.com';
const LOGIN_RE = /^[a-z0-9][a-z0-9._-]{1,39}$/;
const ID_RE = /^[\w-]{1,60}$/;
/* password rule: 8 characters or more, letters and digits, not the identifiant */
const pwBad = (pw, l) => pw.length < 8 ? 'Mot de passe : 8 caractères minimum.' : !/[A-Za-z]/.test(pw) || !/\d/.test(pw) ? 'Mot de passe : mets des lettres et des chiffres.' : (l || '').split(/[._-]/).some(x => x.length >= 3 && pw.toLowerCase().includes(x)) ? "Mot de passe : il ne doit pas contenir l'identifiant ni le nom." : '';
const loginOf = v => String(v || '').trim().toLowerCase();
const emailOf = l => l.includes('@') ? l : l + '@' + LOGIN_DOMAIN;
const DEF_ENT = 'IMACAB · Direction Production';

const cleanLogo = v => v && typeof v.data === 'string' && /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(v.data) && v.data.length < 400000 && +v.w > 0 && +v.h > 0 ? { data: v.data, w: +v.w, h: +v.h } : null;
let DEF_LG = null; /* built-in IMACAB logo (img/logo.png), read at start */
/* personal settings of each account (prefs/<uid>): list of maintenance people and planning of the preventive stops.
   An agent reads his own; the administrator reads all of them (to know each agent's planning). */
let PREFS = new Map(), myiErr = '', planDirty = false;
const myPrefs = () => (ME && PREFS.get(ME.uid)) || {};
const myI = () => cleanList(myPrefs().intervenants);
const prefRef = () => FB.doc(fb.db, 'prefs', ME.uid);
const cleanNames = t => [...new Set(String(t || '').split('\n').map(x => x.replace(/[,;]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60)).filter(Boolean))].slice(0, 60);
let S = { machines: DEF_MACHINES.slice(), agent: '', entete: DEF_ENT, plan: normPlan(null), intervenants: [], logo: null, objTaux: '', objAgents: {} };
const logoNow = () => S.logo || DEF_LG;
let logoDraft; /* undefined: unchanged; null: back to the IMACAB logo; object: new logo not saved yet */
const cleanList = v => Array.isArray(v) ? v.filter(x => typeof x === 'string' && x.trim()).map(x => x.trim()) : [];
const splitNames = v => String(v ?? '').split(/\s*[,;]\s*/).filter(Boolean);
const cleanPlan = normPlan;
const recs = new Map();
let mode = 'wait', exportRows = [];
/* signed-in agent and machine base (Firebase mode) */
let fb = null, ME = null, BASE = [], USERS = [], SC = { ms: [], agent: '', zones: [] }, scopeSet = new Set();
const ui = { view: 'saisie', type: 'bon', edit: null, tb: 'w', rk: 'hebdo', rp: '', sample: false, iv: { t: '', m: '' }, scope: '',
  jf: { from: addD(today(), -30), to: today(), type: '', mach: '', stat: '', q: '' } };
const LOCAL = () => mode === 'local';
const isAdmin = () => LOCAL() || !!(ME && ME.role === 'admin');

/* ---------- small helpers ---------- */
const loading = {};
const lib = k => loading[k] || (loading[k] = new Promise((ok, ko) => {
  const [u, g] = LIBS[k];
  if (window[g]) return ok(window[g]);
  const s = document.createElement('script');
  s.src = u;
  s.onload = () => window[g] ? ok(window[g]) : ko(new Error('bibliothèque non chargée'));
  s.onerror = () => { delete loading[k]; ko(new Error('générateur non chargé : vérifie la connexion et recharge la page')); };
  document.head.appendChild(s);
}));
let toastT;
const toast = (t, bad) => { const e = $('#toast'); e.textContent = t; e.className = 'toast' + (bad ? ' bad' : ''); e.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => { e.hidden = true; }, bad ? 6000 : 3500); };
const note = t => { $('#note').textContent = t || ''; };
const ERR = { 'permission-denied': "pas le droit sur cette machine ou ce compte (vérifie les règles Firestore et ton compte)", unavailable: 'pas de connexion, réessaie', 'resource-exhausted': 'quota gratuit Firebase dépassé pour aujourd’hui', 'failed-precondition': 'opération refusée par la base', 'deadline-exceeded': 'la base met trop de temps à répondre', 'not-found': 'élément introuvable', unauthenticated: 'session expirée : reconnecte-toi', 'invalid-argument': 'donnée refusée par la base' };
const errMsg = e => ERR[e && e.code] || ERR[String(e && e.code || '').replace(/^firestore\//, '')] || (e && e.message) || 'erreur inconnue';
const newId = () => 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const all = () => LOCAL() ? [...recs.values()] : [...recs.values()].filter(r => scopeSet.has(r.machine));
const machineList = () => { const m = [...S.machines]; all().forEach(r => { if (r.machine && !m.includes(r.machine)) m.push(r.machine); }); return m; };
const machinesFor = (t, cur) => {
  const m = S.machines.slice();
  if (cur && !m.includes(cur)) m.push(cur);
  return m;
};
/* preventive plan limited to the machines shown */
const typesNow = () => TORDER;
/* preventive plan: each agent's own planning for his machines; the machines of an agent who has none follow the zone planning */
function planSources() {
  if (LOCAL() || !ME) return [{ plan: S.plan, has: () => true }];
  const owners = ME.role === 'admin' ? USERS.filter(u => u.actif !== false) : [ME];
  const own = owners.map(u => ({ p: PREFS.get(u.uid), ms: cleanList(u.machines) })).filter(o => o.p && Array.isArray(o.p.plan))
    .map(o => ({ plan: o.p.plan, has: m => o.ms.includes(m) }));
  return [...own, { plan: S.plan, has: m => !own.some(o => o.has(m)) }];
}
const planFor = ms => planSources().flatMap(s => normPlan(s.plan).map(p => ({ ...p, ms: p.ms.filter(m => ms.includes(m) && s.has(m)) })))
  .map(p => ({ ...p, one: p.one && p.ms.length > 1 })).filter(p => p.ms.length).sort((a, b) => a.d - b.d);
const tag = t => `<span class="tag" style="--c:${T[t].color}">${esc(T[t].label)}</span>`;
const stat = r => `<span class="st ${!isOpen(r) ? 'c' : r.statut === 'En cours' ? 'e' : 'o'}">${esc(etatOf(r) || (isOpen(r) ? 'Ouvert' : ''))}</span>`;
const qty = r => [r.type === 'prev' && r.duree ? fmtN(num(r.duree)) + ' min' : (r.type === 'nc' || r.type === 'recl') && r.quantite ? fmtN(num(r.quantite)) + ' m' : '', r.type === 'bon' && nReem(r) ? 'reporté ' + nReem(r) + '×' : ''].filter(Boolean).join(' · ');
const closeLbl = r => r.type === 'bon' ? 'Solder' : 'Clôturer';
const iso = () => new Date().toISOString();
/* inside the Android application (APK), the page gets a small bridge to save files on the phone */
const APK = window.SuiviAndroid && typeof window.SuiviAndroid.version === 'function' ? window.SuiviAndroid : null;

/* ---------- photos (pannes, NC, réclamations, écarts) ---------- */
let pend = null; /* pend: photo chosen in the form, not saved yet */
const urlCache = new Map();
const idbOpen = () => new Promise((ok, ko) => {
  if (!window.indexedDB) return ko(new Error('stockage photo indisponible dans ce navigateur'));
  const q = indexedDB.open('suiviTechniquePhotos', 1);
  q.onupgradeneeded = () => q.result.createObjectStore('p');
  q.onsuccess = () => ok(q.result); q.onerror = () => ko(new Error('stockage photo indisponible dans ce navigateur'));
});
const idbDo = (rw, fn) => idbOpen().then(d => new Promise((ok, ko) => {
  const t = d.transaction('p', rw ? 'readwrite' : 'readonly'), q = fn(t.objectStore('p'));
  t.oncomplete = () => ok(q.result); t.onerror = t.onabort = () => ko(new Error('stockage photo plein ou bloqué'));
}));
async function shrink(file, max = 1600, q = 0.72) {
  if (file.type && !/^image\//.test(file.type)) throw new Error("ce fichier n'est pas une image");
  let src, w, h;
  try { src = await createImageBitmap(file, { imageOrientation: 'from-image' }); w = src.width; h = src.height; }
  catch (e) {
    src = await new Promise((ok, ko) => { const i = new Image(), u = URL.createObjectURL(file); i.onload = () => { URL.revokeObjectURL(u); ok(i); }; i.onerror = () => { URL.revokeObjectURL(u); ko(new Error("format d'image non lu : prends la photo en JPEG")); }; i.src = u; });
    w = src.naturalWidth; h = src.naturalHeight;
  }
  const k = Math.min(1, max / Math.max(w, h)), c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(w * k)); c.height = Math.max(1, Math.round(h * k));
  c.getContext('2d').drawImage(src, 0, 0, c.width, c.height);
  if (src.close) src.close();
  return new Promise((ok, ko) => c.toBlob(b => b ? ok(b) : ko(new Error('photo illisible')), 'image/jpeg', q));
}
const blobURL = b => new Promise((ok, ko) => { const f = new FileReader(); f.onload = () => ok(f.result); f.onerror = () => ko(new Error('photo illisible')); f.readAsDataURL(b); });
/* Firebase: the photo is a JPEG data URL in photos/<id> (under 1 Mo per document, no paid storage needed) */
async function storePhoto(blob, machine) {
  if (LOCAL()) { const k = 'L:' + newId(); await idbDo(true, st => st.put(blob, k)); urlCache.set(k, URL.createObjectURL(blob)); return k; }
  let d = await blobURL(blob);
  if (d.length > 900000) d = await blobURL(await shrink(blob, 1024, 0.6));
  if (d.length > 900000) throw new Error('photo trop lourde');
  const id = newId();
  await commit(fbWrite(b => b.set(FB.doc(fb.db, 'photos', id), { m: machine, d, at: iso(), by: ME.nom })));
  urlCache.set('F:' + id, d);
  return 'F:' + id;
}
async function photoSrc(v) {
  if (!v) return '';
  if (urlCache.has(v)) return urlCache.get(v);
  let u = '';
  if (v.startsWith('L:')) { const b = await idbDo(false, st => st.get(v)).catch(() => null); u = b ? URL.createObjectURL(b) : ''; }
  else if (v.startsWith('F:') && fb) { const d = await FB.getDoc(FB.doc(fb.db, 'photos', v.slice(2))).catch(() => null); u = d && d.exists() ? String(d.data().d || '') : ''; if (!/^data:image\/(jpeg|png|webp);base64,/.test(u)) u = ''; }
  urlCache.set(v, u);
  return u;
}
const dropPend = () => { if (pend) URL.revokeObjectURL(pend.url); pend = null; };
const photoNote = () => LOCAL() ? "La photo reste dans ce navigateur, sur cet appareil (elle n'est pas dans la sauvegarde .json)." : 'La photo est enregistrée avec la saisie : elle se voit sur le PC et le téléphone.';
async function showFormPhoto() {
  const img = $('#f_photo_img'); if (!img) return;
  const v = $('#f_photo').value, u = pend ? pend.url : await photoSrc(v);
  if (img !== $('#f_photo_img')) return;
  img.hidden = !u; if (u) img.src = u; else img.removeAttribute('src');
  $('#f_photo_rm').hidden = !u && !v;
  $('#f_photo_lb').firstChild.textContent = u || v ? 'Changer la photo' : 'Prendre ou choisir une photo';
}
async function viewPhoto(v, src) {
  const u = src || await photoSrc(v);
  if (!u) { toast('Photo introuvable sur cet appareil', true); return; }
  $('#dlgPimg').src = u; $('#dlgPimg').alt = 'Photo';
  $('#dlgP').showModal();
}
$('#dlgPno').addEventListener('click', () => $('#dlgP').close());

/* ---------- storage ---------- */
/* mode: wait (loading), fb (Firebase, signed in), local (demo, this browser only), auth (sign-in screen), off */
let pendN = 0, synced = new Set(), unsubs = [], subs = new Map(), docIds = new Map(), unsubMe = null, sharedRole = '';
const MODE_T = { fb: 'Synchronisé', wait: 'Connexion à la base…', offline: 'Hors connexion : les saisies restent sur cet appareil', local: 'Mode démo : enregistré sur cet appareil', auth: 'Non connecté', off: 'Base indisponible' };
function setMode(m) { mode = m; showStatus(); }
function showStatus() {
  let k = mode;
  if (mode === 'fb' || mode === 'wait') {
    const ready = synced.has('settings') && synced.has('base') && [...subs.keys()].every(m => synced.has(m));
    k = !navigator.onLine ? 'offline' : ready ? 'fb' : 'wait';
  }
  const e = $('#mode'); e.dataset.m = k === 'fb' ? 'db' : k === 'offline' || k === 'local' ? 'local' : k === 'off' ? 'off' : 'wait';
  $('#modeT').textContent = MODE_T[k] + (pendN && !LOCAL() ? ' · ' + pendN + ' en attente d’envoi' : '');
  const info = { fb: "Les saisies sont enregistrées dans la base Firebase de l'application : tu les retrouves sur le PC et le téléphone, et l'administrateur les voit. Sans réseau, elles restent sur l'appareil et partent dès que la connexion revient.",
    local: "Mode démo : les saisies sont enregistrées dans ce navigateur, sur cet appareil seulement. Si l'historique du navigateur est vidé, elles sont perdues.",
    wait: 'Connexion à la base en cours…', off: 'La base ne répond pas.' };
  $('#p_info').textContent = info[mode === 'fb' || mode === 'wait' ? 'fb' : mode] || '';
}
addEventListener('online', showStatus); addEventListener('offline', showStatus);
const lsSave = () => {
  try { localStorage.setItem(LS, JSON.stringify({ settings: S, records: [...recs.values()] })); }
  catch (e) { throw new Error('stockage du navigateur plein ou bloqué'); }
};
function startLocal() {
  try { const d = JSON.parse(localStorage.getItem(LS) || 'null'); if (d) { if (d.settings) { S = Object.assign(S, d.settings); S.objTaux = cleanObj(S.objTaux); S.objAgents = cleanObjMap(S.objAgents); S.plan = cleanPlan(S.plan); S.intervenants = cleanList(S.intervenants); S.logo = cleanLogo(d.settings.logo); } (Array.isArray(d.records) ? d.records : []).forEach(x => { const r = safeRec(x); if (r && ID_RE.test(r.id || '') && isType(normalize(r).type)) recs.set(r.id, r); }); } }
  catch (e) { note("Le stockage du navigateur n'est pas accessible : les saisies ne seront pas gardées."); }
  ME = null; setMode('local');
  try { localStorage.setItem('suiviTechnique.demoOn', '1'); } catch (e) { /* private mode */ }
  document.body.classList.remove('noauth');
  $('#user').hidden = false; $('#scope').hidden = true;
  $('#userT').innerHTML = '<b>Mode démo</b>'; $('#logout').textContent = 'Quitter le mode démo';
  renderAll();
}

/* ----- Firebase ----- */
function fbInit() {
  const app = FB.initializeApp(FBC), auth = FB.initializeAuth(app, { persistence: [FB.indexedDBLocalPersistence, FB.browserLocalPersistence, FB.browserSessionPersistence] });
  let db;
  try { db = FB.initializeFirestore(app, { localCache: FB.persistentLocalCache({ tabManager: FB.persistentMultipleTabManager() }) }); }
  catch (e) { db = FB.initializeFirestore(app, { localCache: FB.memoryLocalCache() }); }
  const emu = window.SUIVI_EMULATORS; /* tests only */
  if (emu) { FB.connectAuthEmulator(auth, emu.auth, { disableWarnings: true }); FB.connectFirestoreEmulator(db, emu.host, emu.port); }
  fb = { app, auth, db };
  if (emu) window.__suiviTest = () => ({ fb, ME, recs });
  FB.onAuthStateChanged(auth, u => { if (u) startSession(u); else endSession(); });
}
/* listener that retries a few times: right after a change of account or base, the server can refuse for a moment */
function watch(ref, meta, onNext, onFail) {
  let stop = null, dead = false, t = null;
  const go = n => { stop = FB.onSnapshot(ref, { includeMetadataChanges: meta }, onNext, e => {
    if (dead) return;
    if (n < 4 && /permission-denied|unavailable/.test(e.code || '')) t = setTimeout(() => { if (!dead) go(n + 1); }, 1000 * 2 ** n); else onFail(e);
  }); };
  go(0);
  return () => { dead = true; clearTimeout(t); if (stop) stop(); };
}
const fbWrite = fn => { const b = FB.writeBatch(fb.db); fn(b); return b; };
/* send a write; offline it stays queued on this device and is sent when the network is back */
function commit(batch) {
  pendN++; showStatus();
  const w = batch.commit().finally(() => { pendN--; showStatus(); });
  return Promise.race([w, new Promise(ok => setTimeout(() => ok('later'), 2500))]).then(x => {
    if (x === 'later') w.catch(e => toast('Pas enregistré dans la base : ' + errMsg(e), true));
    return x;
  });
}
const monthRef = (m, date) => FB.doc(fb.db, 'machines', m, 'months', String(date).slice(0, 7));
const canWrite = m => LOCAL() || (ME && (ME.role === 'admin' || ME.machines.includes(m)));
const cleanRec = r => JSON.parse(JSON.stringify(r));

function showAuth(which, msg) {
  document.body.classList.add('noauth');
  VIEWS.forEach(v => { $('#v-' + v).hidden = true; });
  $('#v-auth').hidden = false;
  $('#lf').hidden = which !== 'login'; $('#sf').hidden = which !== 'setup'; $('#cfgBox').hidden = which !== 'config'; $('#npBox').hidden = which !== 'noprofile';
  if (which === 'noprofile') $('#npT').textContent = msg || '';
  $('#authErr').textContent = which === 'noprofile' ? '' : msg || '';
  const f = { login: '#l_id', setup: '#s_nom' }[which]; if (f) setTimeout(() => $(f).focus(), 0);
}
async function endSession() {
  stopListeners(); ME = null; USERS = []; BASE = []; PREFS = new Map(); myiErr = ''; planDirty = false; $('#me_interv_msg').textContent = ''; $('#me_plan_msg').textContent = ''; recs.clear(); docIds.clear(); synced.clear(); urlCache.clear();
  setMode('auth');
  let setup = true;
  try { setup = (await FB.getDoc(FB.doc(fb.db, 'config/setup'))).exists(); } catch (e) { setup = true; }
  if (ME) return;
  showAuth(setup ? 'login' : 'setup');
}
function stopListeners() {
  unsubs.forEach(u => u()); unsubs = [];
  subs.forEach(u => u()); subs.clear();
  if (unsubMe) { unsubMe(); unsubMe = null; }
  sharedRole = '';
}
function startSession(u) {
  stopListeners(); setMode('wait');
  unsubMe = watch(FB.doc(fb.db, 'users', u.uid), true, snap => {
    if (snap.metadata.hasPendingWrites) return; /* wait for the server (first installation) */
    if (!snap.exists()) { ME = null; showAuth('noprofile', "Ce compte n'a pas encore de profil dans l'application. Demande à l'administrateur de le créer."); return; }
    const v = snap.data();
    if (v.actif === false) { ME = null; showAuth('noprofile', "Ton compte est désactivé. Demande à l'administrateur."); return; }
    ME = { uid: u.uid, login: v.login || '', nom: v.nom || v.login || '', role: v.role === 'admin' ? 'admin' : 'agent', machines: cleanList(v.machines) };
    if (sharedRole !== ME.role) subscribeShared();
    /* administrator: "Mes machines" by default when the base gives him machines, until he picks another view */
    if (ME.role === 'admin' && (!ui.scope || ui.scopeAuto)) { ui.scope = ME.machines.length ? 'me' : '*'; ui.scopeAuto = true; }
    document.body.classList.remove('noauth'); $('#v-auth').hidden = true; $('#user').hidden = false;
    $('#userT').innerHTML = '<b>' + esc(ME.nom) + '</b> · ' + (ME.role === 'admin' ? 'administrateur' : 'agent technique');
    applyScope(); renderAll(); showMyPlan(); renderMe();
  }, e => showAuth('noprofile', 'Profil illisible : ' + errMsg(e)));
}
function subscribeShared() {
  unsubs.forEach(u => u()); unsubs = []; sharedRole = ME.role;
  const fail = k => e => { synced.add(k); showStatus(); note('Erreur de la base (' + k + ') : ' + errMsg(e)); };
  unsubs.push(watch(FB.doc(fb.db, 'config/settings'), true, s => {
    const v = s.exists() ? s.data() : {};
    S = Object.assign(S, { entete: v.entete ?? DEF_ENT, plan: cleanPlan(v.plan), intervenants: cleanList(v.intervenants), logo: cleanLogo(v.logo), objTaux: cleanObj(v.objTaux), objAgents: cleanObjMap(v.objAgents) });
    if (!s.metadata.fromCache) synced.add('settings');
    showLogo(); renderSettings(); renderData(); if (!ui.edit) refreshForm(); showStatus();
  }, fail('paramètres')));
  unsubs.push(watch(FB.doc(fb.db, 'config/base'), true, s => {
    BASE = cleanBase(s.exists() ? s.data().rows : []);
    if (!s.metadata.fromCache) synced.add('base');
    applyScope(); renderAll(); refreshZoneLists(); showStatus();
  }, fail('base machines')));
  const gotPrefs = () => { myiErr = ''; showMyInterv(); showMyPlan(); if (ME) renderMe(); renderData(); if (!ui.edit) refreshForm(); };
  const prefsFail = e => { PREFS = new Map(); myiErr = /permission/.test(e.code || '') ? 'rules' : errMsg(e); showMyInterv(); showMyPlan(); };
  if (ME.role === 'admin') unsubs.push(watch(FB.collection(fb.db, 'prefs'), false, s => { PREFS = new Map(s.docs.map(d => [d.id, d.data()])); gotPrefs(); }, prefsFail));
  else unsubs.push(watch(FB.doc(fb.db, 'prefs', ME.uid), false, s => { PREFS = new Map(s.exists() ? [[ME.uid, s.data()]] : []); gotPrefs(); }, prefsFail));
  if (ME.role === 'admin') unsubs.push(watch(FB.collection(fb.db, 'users'), false, s => {
    USERS = s.docs.map(d => Object.assign({ uid: d.id }, d.data())).sort((a, b) => String(a.nom).localeCompare(String(b.nom)));
    renderUsers(); renderData();
  }, fail('comptes')));
}
const cleanBase = v => (Array.isArray(v) ? v : []).filter(r => r && typeof r.m === 'string' && r.m).map(r => ({ z: String(r.z || ''), a: String(r.a || ''), m: r.m }));
const baseMachines = () => BASE.map(b => b.m);
const agentMachines = (nom, base = BASE) => base.filter(b => b.a && b.a === String(nom || '').trim().toUpperCase()).map(b => b.m);
const visMachines = () => !ME ? [] : ME.role === 'admin' ? [...new Set([...baseMachines(), ...ME.machines])] : ME.machines.slice();
function scopeInfo() {
  if (LOCAL()) return { ms: S.machines, agent: S.agent, zones: [] };
  const zoneOf = m => (BASE.find(b => b.m === m) || {}).z || '';
  let ms = visMachines(), agent = ME ? ME.nom : '';
  const s = ui.scope;
  if (ME && ME.role === 'admin') {
    if (s === 'me') ms = ME.machines.slice();
    else if (s.startsWith('a:')) { agent = s.slice(2); ms = agentMachines(agent); }
    else if (s.startsWith('z:')) ms = BASE.filter(b => b.z === s.slice(2)).map(b => b.m);
  }
  return { ms, agent, zones: [...new Set(ms.map(zoneOf).filter(Boolean))] };
}
function applyScope() {
  if (LOCAL() || !ME) return;
  const sel = $('#scope');
  if (ME.role === 'admin') {
    const ag = [...new Set(BASE.map(b => b.a).filter(Boolean))].sort(), zs = [...new Set(BASE.map(b => b.z).filter(Boolean))].sort();
    const opts = [...(ME.machines.length ? [['me', 'Mes machines (' + ME.machines.length + ')']] : []), ['*', 'Toutes les machines (' + visMachines().length + ')'],
      ...ag.filter(a => a !== ME.nom).map(a => ['a:' + a, a + ' (' + agentMachines(a).length + ')']), ...zs.map(z => ['z:' + z, 'Zone ' + z])];
    if (!opts.some(o => o[0] === ui.scope)) ui.scope = opts[0][0];
    sel.innerHTML = opts.map(([v, l]) => `<option value="${esc(v)}"${v === ui.scope ? ' selected' : ''}>${esc(l)}</option>`).join('');
    sel.hidden = false;
  } else sel.hidden = true;
  SC = scopeInfo(); S.machines = SC.ms.slice(); scopeSet = new Set(SC.ms);
  syncSubs();
}
/* one listener per machine: machines/<machine>/months/<YYYY-MM> = { r: { <id>: record } } */
function syncSubs() {
  const want = new Set(visMachines());
  for (const [m, u] of subs) if (!want.has(m)) { u(); subs.delete(m); synced.delete(m); for (const [k, ids] of docIds) if (k.startsWith(m + '|')) { ids.forEach(id => { const r = recs.get(id); if (r && r.machine === m) recs.delete(id); }); docIds.delete(k); } }
  for (const m of want) if (!subs.has(m)) subs.set(m, watch(FB.collection(fb.db, 'machines', m, 'months'), true, snap => {
    for (const ch of snap.docChanges()) {
      const ym = ch.doc.id, k = m + '|' + ym, before = docIds.get(k) || new Set();
      const drop = id => { const r = recs.get(id); if (r && r.machine === m && String(r.date).slice(0, 7) === ym) recs.delete(id); };
      if (ch.type === 'removed') { before.forEach(drop); docIds.delete(k); continue; }
      const R = ch.doc.data().r || {}, now = new Set(Object.keys(R));
      before.forEach(id => { if (!now.has(id)) drop(id); });
      now.forEach(id => { const r = ID_RE.test(id) && safeRec(R[id]); if (r && isType(normalize(r).type)) recs.set(id, Object.assign(r, { id, machine: m })); });
      docIds.set(k, now);
    }
    if (!snap.metadata.fromCache) synced.add(m);
    showStatus(); renderData();
  }, e => { synced.add(m); showStatus(); note('Machine ' + m + ' : ' + errMsg(e)); }));
  showStatus();
}

async function put(rec, old) {
  normalize(rec);
  rec.updatedAt = iso();
  if (LOCAL()) { const prev = recs.get(rec.id); recs.set(rec.id, rec); try { lsSave(); } catch (e) { if (prev) recs.set(rec.id, prev); else recs.delete(rec.id); throw e; } renderData(); return; }
  if (!fb || !ME) throw new Error('pas connecté');
  if (!canWrite(rec.machine)) throw new Error("la machine " + rec.machine + " n'est pas dans ton compte");
  if (!old) rec.by = ME.nom;
  rec.updatedBy = ME.nom;
  const clean = cleanRec(rec), b = FB.writeBatch(fb.db);
  b.set(monthRef(rec.machine, rec.date), { r: { [rec.id]: clean } }, { mergeFields: [new FB.FieldPath('r', rec.id)] });
  if (old && (old.machine !== rec.machine || old.date.slice(0, 7) !== rec.date.slice(0, 7))) b.update(monthRef(old.machine, old.date), new FB.FieldPath('r', old.id), FB.deleteField());
  if (old && old.photo && old.photo !== rec.photo && old.photo.startsWith('F:')) b.delete(FB.doc(fb.db, 'photos', old.photo.slice(2)));
  recs.set(rec.id, clean); renderData();
  await commit(b);
}
/* many records at once (import): 200 per write */
async function putMany(list) {
  if (LOCAL()) { list.forEach(r => { normalize(r); recs.set(r.id, r); }); lsSave(); renderData(); return; }
  for (let i = 0; i < list.length; i += 200) {
    const b = FB.writeBatch(fb.db);
    list.slice(i, i + 200).forEach(r => { normalize(r); r.updatedBy = ME.nom; b.set(monthRef(r.machine, r.date), { r: { [r.id]: cleanRec(r) } }, { mergeFields: [new FB.FieldPath('r', r.id)] }); });
    await commit(b);
  }
}
async function remove(rec) {
  if (LOCAL()) { recs.delete(rec.id); lsSave(); renderData(); return; }
  if (!canWrite(rec.machine)) throw new Error("la machine " + rec.machine + " n'est pas dans ton compte");
  const b = FB.writeBatch(fb.db);
  b.update(monthRef(rec.machine, rec.date), new FB.FieldPath('r', rec.id), FB.deleteField());
  if (rec.photo && rec.photo.startsWith('F:')) b.delete(FB.doc(fb.db, 'photos', rec.photo.slice(2)));
  recs.delete(rec.id); renderData();
  await commit(b);
}
async function saveFile(name, data) {
  if (APK) {
    const b64 = await new Promise((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(',')[1] || ''); r.onerror = () => ko(r.error); r.readAsDataURL(data); });
    APK.saveFile(name, data.type || '', b64);
    return;
  }
  const u = URL.createObjectURL(data), a = document.createElement('a');
  a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 10000);
}

/* ---------- form ---------- */
function fieldHTML(f, v) {
  const h = fieldHTML0(f, v);
  return f.when ? h.replace(/^<(div|fieldset)/, `$& data-when="${f.when[0]}" data-is="${esc(f.when[1])}"`) : h;
}
/* défauts : lignes article / n° bobine / type de défaut / métrage / opérateur */
const DEF_TYPES = () => T.nc.f.find(x => x.k === 'defaut').o;
const deflRow = (l = {}) => `<div class="dline">${DEFL_K.map(([k, lab]) => `<label><span>${lab}</span><input data-c="${k}" value="${esc(l[k] || '')}"${k === 't' ? ' list="deftypes"' : k === 'm' ? ' inputmode="decimal"' : ''}></label>`).join('')}<button type="button" class="rm" data-rm aria-label="Retirer ce défaut">×</button></div>`;
const deflRead = () => [...document.querySelectorAll('#f_details .dline')].map(d => Object.fromEntries(DEFL_K.map(([k]) => [k, d.querySelector(`[data-c="${k}"]`).value.trim()]))).filter(l => DEFL_K.some(([k]) => l[k]));
/* with detail lines, the total of défauts is their number */
function syncDefl() {
  if (ui.type !== 'defm' || !$('#f_details')) return;
  const n = deflRead().length, t = $('#f_nbDefauts');
  t.readOnly = n > 0; t.classList.toggle('ro', n > 0);
  if (n) t.value = n;
  $('#f_details_msg').textContent = n ? 'Total des défauts = ' + n + ' ligne' + (n > 1 ? 's' : '') + ' du détail.' : 'Sans détail, écris le total des défauts à la main.';
  const x = tauxOf(num(t.value), num($('#f_nbBobines').value)); $('#f_taux').value = x === null ? '' : x;
}
function fieldHTML0(f, v) {
  const id = 'f_' + f.k, req = f.req ? ' required aria-required="true"' : '', star = f.req ? ' <b class="rq" aria-hidden="true">*</b>' : '';
  v = v ?? '';
  if (f.t === 'machine') return `<fieldset class="full chips" id="f_machine"><legend>${esc(f.l)}${star}</legend>${machinesFor(ui.type, ui.edit ? v : '').map((m, i) => `<label class="chip"><input type="radio" name="machine" id="m_${i}" value="${esc(m)}"${m === v ? ' checked' : ''}><span>${esc(m)}</span></label>`).join('')}</fieldset>`;
  const lab = `<label for="${id}">${esc(f.l)}${star}</label>`;
  if (f.t === 'people') {
    const IV = intervList();
    if (!IV.length) return `<div class="full">${lab}<input id="${id}" type="text" value="${esc(v)}" placeholder="Astuce : ajoute tes intervenants dans Paramètres"></div>`;
    const sel = splitNames(v), other = sel.filter(x => !IV.includes(x));
    return `<fieldset class="full chips" id="${id}"><legend>${esc(f.l)}</legend>${IV.map((m, i) => `<label class="chip"><input type="checkbox" id="${id}_${i}" value="${esc(m)}"${sel.includes(m) ? ' checked' : ''}><span>${esc(m)}</span></label>`).join('')}<input id="${id}_x" class="other" type="text" value="${esc(other.join(', '))}" placeholder="Autre intervenant" aria-label="Autre intervenant"></fieldset>`;
  }
  if (f.t === 'select') {
    const o = v && !f.o.includes(v) ? [...f.o, v] : f.o;
    return `<div>${lab}<select id="${id}"${req}><option value=""></option>${o.map(x => `<option${x === v ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></div>`;
  }
  if (f.t === 'photo') return `<div class="full"><span class="lbl">${esc(f.l)}</span><input type="hidden" id="${id}" value="${esc(v)}"><div class="phw"><img id="${id}_img" alt="Photo" hidden><label class="file" id="${id}_lb">Prendre ou choisir une photo<input type="file" id="${id}_in" accept="image/*"></label><button type="button" id="${id}_rm" hidden>Retirer la photo</button></div><p class="mut small" id="${id}_msg">${esc(photoNote())}</p></div>`;
  if (f.t === 'defl') return `<fieldset class="full defl" id="${id}"><legend>${esc(f.l)}</legend><div class="dlines">${defLines(v).map(deflRow).join('')}</div>`
    + `<datalist id="deftypes">${DEF_TYPES().map(x => `<option value="${esc(x)}">`).join('')}</datalist><button type="button" id="${id}_add">+ Ajouter un défaut</button><p class="mut small" id="${id}_msg"></p></fieldset>`;
  if (f.t === 'area') return `<div class="full">${lab}<textarea id="${id}" rows="3"${req} placeholder="${esc(f.ph || '')}">${esc(v)}</textarea></div>`;
  const type = { num: 'number', time: 'time', date: 'date', text: 'text' }[f.t];
  const extra = f.ro ? ' readonly tabindex="-1" class="ro"' : f.t === 'num' ? ' inputmode="decimal" min="0" step="any"' : f.k === 'date' ? ` min="${Y0}-01-01" max="${today()}"` : '';
  return `<div>${lab}<input id="${id}" type="${type}"${extra} value="${esc(v)}" placeholder="${esc(f.ph || '')}"${req}></div>`;
}
function readForm() {
  const o = {};
  allFields(ui.type).forEach(f => {
    if (f.t === 'machine') { const r = document.querySelector('input[name=machine]:checked'); o.machine = r ? r.value : ''; }
    else if (f.t === 'defl') { const L = deflRead(); o[f.k] = L.length ? JSON.stringify(L) : ''; }
    else if (f.t === 'people' && document.getElementById('f_' + f.k + '_x')) {
      const box = document.getElementById('f_' + f.k);
      o[f.k] = [...[...box.querySelectorAll('input[type=checkbox]:checked')].map(x => x.value), ...splitNames(document.getElementById('f_' + f.k + '_x').value)].join(', ');
    }
    else { const e = document.getElementById('f_' + f.k); if (e) o[f.k] = e.value.trim(); }
  });
  allFields(ui.type).forEach(f => { if (!shown(f, o)) o[f.k] = ''; });
  return o;
}
function renderForm(v = {}) {
  if (!ui.edit && !typesNow().includes(ui.type)) ui.type = 'bon';
  const t = ui.type;
  $('#types').innerHTML = (ui.edit ? TORDER : typesNow()).map(k => `<button type="button" data-t="${k}" aria-pressed="${k === t}"${ui.edit && k !== t ? ' disabled' : ''}><i style="background:${T[k].color}"></i>${esc(T[k].label)}</button>`).join('');
  const def = { date: today(), statut: 'Ouvert', realise: t === 'prev' ? 'Réalisé' : '', arret: t === 'prev' ? 'Oui' : '', etatBon: t === 'bon' ? 'En cours' : '', typeInt: t === 'bon' && !ui.edit ? 'Curative' : '', prevu: t === 'bon' && !ui.edit ? today() : '' };
  if (t === 'prev' && !ui.edit && v.statut === undefined) def.statut = 'Clôturé';
  $('#fields').innerHTML = allFields(t).map(f => fieldHTML(f, v[f.k] !== undefined && v[f.k] !== '' ? v[f.k] : def[f.k])).join('');
  $('#fhead').textContent = (ui.edit ? 'Modifier : ' : 'Nouvelle saisie : ') + T[t].label;
  $('#fcancel').hidden = $('#fdel').hidden = !ui.edit;
  $('#ferr').textContent = '';
  applyWhen();
  syncDefl();
  showFormPhoto();
  renderDay();
}
function applyWhen() {
  document.querySelectorAll('#fields [data-when]').forEach(el => { const s = document.getElementById('f_' + el.dataset.when); el.hidden = !s || s.value !== el.dataset.is; });
}
const keepForm = () => { const v = readForm(); dropPend(); renderForm({ date: v.date, poste: v.poste, machine: v.machine }); };
const refreshForm = () => renderForm(readForm());
function renderDay() {
  const e = document.getElementById('f_date'), d = (e && e.value) || today();
  $('#dayLbl').textContent = d === today() ? "jour" : fr(d);
  const list = all().filter(r => r.date === d).sort((a, b) => TORDER.indexOf(a.type) - TORDER.indexOf(b.type) || String(a.createdAt).localeCompare(String(b.createdAt)));
  const PL = planFor(S.machines), pp = prevPlan(PL, all(), d, d);
  /* for a "one of them" slot, suggest first the machine not yet stopped this week */
  const week = prevPlan(PL, all(), monday(d), addD(monday(d), 6)).list.filter(o => o.rec).map(o => o.rec.machine);
  const pick = o => { const rest = o.ms.filter(m => !week.includes(m)); return rest.length ? rest : o.ms; };
  $('#dayPrev').innerHTML = pp.list.length ? `<h3>Arrêt préventif prévu ${d === today() ? "aujourd'hui" : 'ce jour'}</h3>` + pp.list.map(o => `<div class="pv"><b>${esc(o.m)}</b>${!o.rec && o.one ? ' <span class="mut small">une seule machine, pas les deux ensemble</span>' : ''} ${o.rec ? `<span class="st ${o.done ? 'c' : 'o'}">${esc(prevEtat(o.rec))}</span> <button type="button" data-id="${esc(o.rec.id)}">Voir</button>`
    : pick(o).map((m, i) => `<button type="button" class="${i ? '' : 'pri'}" data-prev="${esc(m)}">${o.one ? 'Saisir ' + esc(m) : "Saisir l'arrêt préventif"}</button>`).join(' ')}</div>`).join('') : '';
  $('#dayList').innerHTML = list.length ? list.map(r => `<button type="button" class="item" data-id="${esc(r.id)}">${tag(r.type)}<b>${esc(r.machine)}</b>${stat(r)}<span class="it">${esc(trunc(subj(r), 110)) || '—'}${qty(r) ? ' · ' + qty(r) : ''}</span></button>`).join('')
    : `<p class="mut">Aucune saisie ${d === today() ? "aujourd'hui" : 'le ' + fr(d)}.</p>`;
}
function editRec(id) {
  const r = recs.get(id); if (!r) return;
  dropPend();
  ui.type = r.type; ui.edit = id;
  location.hash = '#saisie';
  renderForm(r);
  window.scrollTo(0, 0);
  $('#fhead').focus?.();
}
$('#types').addEventListener('click', e => {
  const b = e.target.closest('button[data-t]'); if (!b || ui.edit) return;
  const v = readForm(); ui.type = b.dataset.t; dropPend();
  renderForm({ date: v.date, poste: v.poste, machine: v.machine });
});
$('#fields').addEventListener('input', e => {
  const id = e.target.id;
  if (id === 'f_debut' || id === 'f_fin') {
    const a = $('#f_debut').value, b = $('#f_fin').value;
    if (a && b) { const m = (+b.slice(0, 2) * 60 + +b.slice(3, 5)) - (+a.slice(0, 2) * 60 + +a.slice(3, 5)); $('#f_duree').value = m < 0 ? m + 1440 : m; }
  }
  if (e.target.closest('#f_details')) syncDefl();
  if ((id === 'f_nbBobines' || id === 'f_nbDefauts') && ui.type === 'defm') { const t = tauxOf(num($('#f_nbDefauts').value), num($('#f_nbBobines').value)); $('#f_taux').value = t === null ? '' : t; }
  if ((id === 'f_arret' || id === 'f_realise') && ui.type === 'prev') $('#f_statut').value = $('#f_arret').value === 'Oui' && $('#f_realise').value === 'Réalisé' ? 'Clôturé' : 'Ouvert';
  if (id === 'f_etatBon' && e.target.value === 'Soldé' && !$('#f_dateSolde').value) $('#f_dateSolde').value = today();
  if (e.target.tagName === 'SELECT') applyWhen();
  if (id === 'f_date') renderDay();
  e.target.removeAttribute('aria-invalid');
});
$('#fields').addEventListener('change', async e => {
  if (e.target.name === 'machine') $('#f_machine').removeAttribute('aria-invalid');
  if (e.target.id !== 'f_photo_in') return;
  const file = e.target.files[0], msg = $('#f_photo_msg'); e.target.value = '';
  if (!file) return;
  msg.textContent = 'Préparation de la photo…';
  try {
    const b = LOCAL() ? await shrink(file) : await shrink(file, 1280, 0.7);
    dropPend(); pend = { blob: b, url: URL.createObjectURL(b) };
    msg.textContent = 'Photo prête (' + Math.max(1, Math.round(b.size / 1024)) + ' Ko) : elle sera enregistrée avec la saisie.';
    showFormPhoto();
  } catch (err) { msg.textContent = 'Photo non ajoutée : ' + errMsg(err); }
});
$('#fields').addEventListener('click', e => {
  if (e.target.id === 'f_details_add') {
    const box = $('#f_details .dlines'), last = deflRead().slice(-1)[0] || {};
    if (box.children.length >= 200) return;
    box.insertAdjacentHTML('beforeend', deflRow({ a: last.a, b: last.b, o: last.o })); /* same bobine can have several défauts */
    box.lastElementChild.querySelector(last.b ? '[data-c="t"]' : '[data-c="a"]').focus(); syncDefl(); return;
  }
  if (e.target.closest('#f_details [data-rm]')) { e.target.closest('.dline').remove(); syncDefl(); return; }
  if (e.target.id === 'f_photo_rm') { dropPend(); $('#f_photo').value = ''; $('#f_photo_msg').textContent = photoNote(); showFormPhoto(); }
  if (e.target.id === 'f_photo_img') viewPhoto($('#f_photo').value, pend && pend.url);
});
$('#f').addEventListener('submit', async e => {
  e.preventDefault();
  const v = readForm(), miss = allFields(ui.type).filter(f => f.req && shown(f, v) && !v[f.k]);
  document.querySelectorAll('#fields [aria-invalid]').forEach(x => x.removeAttribute('aria-invalid'));
  if (v.date && (v.date > today() || v.date < Y0 + '-01-01')) miss.push({ k: 'date', l: 'Date (pas dans le futur)' });
  if (ui.type === 'defm' && v.nbBobines && !(num(v.nbBobines) > 0)) miss.push({ k: 'nbBobines', l: 'Total des bobines (plus de 0)' });
  if (ui.type === 'defm') { const L = defLines(v.details); L.forEach((l, i) => { if (!l.t) miss.push({ k: 'details', l: 'Détail ligne ' + (i + 1) + ' : type de défaut' }); }); if (L.length) v.nbDefauts = String(L.length); }
  if (v.dateSolde && (v.dateSolde > today() || v.dateSolde < v.date)) miss.push({ k: 'dateSolde', l: 'Soldé le (entre la date du bon et aujourd’hui)' });
  if (miss.length) {
    miss.forEach(f => document.getElementById('f_' + f.k)?.setAttribute('aria-invalid', 'true'));
    $('#ferr').textContent = 'À compléter : ' + miss.map(f => f.l).join(', ') + '.';
    const first = miss[0].k === 'machine' ? document.querySelector('input[name=machine]') : document.getElementById('f_' + miss[0].k);
    first && first.focus();
    return;
  }
  const old = ui.edit ? recs.get(ui.edit) : null;
  const btn = $('#fsave'); btn.disabled = true;
  try {
    if (pend && 'photo' in v) {
      $('#ferr').textContent = 'Envoi de la photo…';
      try { v.photo = await storePhoto(pend.blob, v.machine); dropPend(); }
      catch (err) { $('#ferr').textContent = 'Photo non enregistrée : ' + errMsg(err) + '. Réessaie, ou retire la photo pour enregistrer sans.'; return; }
      $('#ferr').textContent = '';
    }
    const rec = Object.assign({}, old || { id: newId(), createdAt: new Date().toISOString() }, v, { type: ui.type });
    await put(rec, old);
    toast(old ? 'Modification enregistrée' : T[ui.type].saved || T[ui.type].label + (T[ui.type].m ? ' enregistré' : ' enregistrée'));
    if (rec.type === 'prev' && rec.arret !== 'Non') {
      const mates = normPlan(S.plan).filter(p => p.one && p.ms.includes(rec.machine)).flatMap(p => p.ms).filter(m => m !== rec.machine);
      const clash = all().find(r => r.id !== rec.id && r.type === 'prev' && r.arret !== 'Non' && r.date === rec.date && mates.includes(r.machine));
      if (clash) toast('Enregistré. Attention : ' + rec.machine + ' et ' + clash.machine + ' sont arrêtées le même jour (' + fr(rec.date) + ').', true);
    }
    ui.edit = null;
    renderForm({ date: v.date, poste: v.poste, machine: v.machine });
  } catch (err) { toast('Pas enregistré : ' + errMsg(err), true); }
  finally { btn.disabled = false; }
});
$('#fcancel').addEventListener('click', () => { ui.edit = null; keepForm(); });
$('#fdel').addEventListener('click', () => {
  const r = recs.get(ui.edit); if (!r) return;
  $('#dlgT').textContent = 'Supprimer cette saisie (' + T[r.type].label + ', ' + r.machine + ', ' + fr(r.date) + ') ? Cette action est définitive.';
  $('#dlg').showModal();
});
$('#dlgNo').addEventListener('click', () => $('#dlg').close());
$('#dlgOk').addEventListener('click', async () => {
  $('#dlg').close();
  const r = recs.get(ui.edit); if (!r) return;
  try { await remove(r); ui.edit = null; keepForm(); toast('Saisie supprimée'); } catch (err) { toast('Pas supprimé : ' + errMsg(err), true); }
});
$('#dayList').addEventListener('click', e => { const b = e.target.closest('[data-id]'); if (b) editRec(b.dataset.id); });
$('#dayPrev').addEventListener('click', e => {
  const v = e.target.closest('[data-id]'); if (v) return editRec(v.dataset.id);
  const b = e.target.closest('[data-prev]'); if (!b) return;
  const f = readForm(); ui.type = 'prev'; ui.edit = null;
  renderForm({ date: f.date || today(), poste: f.poste, machine: b.dataset.prev });
  $('#f_arret').focus();
});

/* ---------- row actions: modifier, solder / clôturer, reporter, photo ---------- */
const thumb = r => r.photo ? `<button type="button" class="thumb" data-ph="${esc(r.photo)}" aria-label="Voir la photo${r.bt ? ' du bon ' + esc(r.bt) : ''}"><img alt="" data-ph="${esc(r.photo)}"></button>` : '';
const rowBtns = (r, noThumb) => [noThumb ? '' : thumb(r),
  isOpen(r) ? `<button type="button" class="pri" data-cl="${esc(r.id)}">${closeLbl(r)}</button>` : '',
  isOpen(r) && r.type === 'bon' ? `<button type="button" data-re="${esc(r.id)}">Reporter</button>` : '',
  `<button type="button" data-ed="${esc(r.id)}">Modifier</button>`].join('');
function rowClick(e) {
  const b = e.target.closest('button[data-ed],button[data-cl],button[data-re],button[data-ph],a[data-ed]'); if (!b) return;
  e.preventDefault();
  if (b.dataset.ph) return viewPhoto(b.dataset.ph);
  const r = recs.get(b.dataset.ed || b.dataset.cl || b.dataset.re); if (!r) return;
  if (b.dataset.ed) editRec(r.id); else if (b.dataset.cl) openClose(r); else openReem(r);
}
/* fill photo thumbnails after a table is drawn */
function fillThumbs(root) {
  root.querySelectorAll('img[data-ph]').forEach(async i => { const u = await photoSrc(i.dataset.ph); if (u) i.src = u; else i.closest('button').hidden = true; });
}
document.addEventListener('error', e => { const i = e.target; if (i && i.tagName === 'IMG' && i.dataset.ph) i.closest('button').hidden = true; }, true);

const CLOSEF = { nc: 'action', recl: 'action', essai: 'observations', ecart: 'actionImm', prev: 'description', bon: 'action' };
let d2 = null;
function openD2(kind, r, title, sub, html) {
  d2 = { kind, id: r.id };
  $('#d2h').textContent = title; $('#d2p').textContent = sub; $('#d2fields').innerHTML = html; $('#d2err').textContent = '';
  $('#d2ok').disabled = false;
  $('#dlg2').showModal();
  const f = $('#d2fields').querySelector('textarea,input'); if (f) f.focus();
}
function openClose(r) {
  const k = r.type === 'prev' && r.arret === 'Non' ? 'instructionTxt' : CLOSEF[r.type], f = allFields(r.type).find(x => x.k === k);
  const bon = r.type === 'bon';
  openD2('close', r, bon ? ('Solder le bon ' + (r.bt || '')).trim() : 'Clôturer : ' + T[r.type].label, r.machine + ' · ' + fr(r.date) + ' · ' + trunc(subj(r), 140),
    `<div class="full"><label for="d2_a">${esc(f.l)}</label><textarea id="d2_a" rows="4" placeholder="Ce qui a été fait">${esc(r[k] || '')}</textarea></div>`
    + (bon ? `<div><label for="d2_d">Soldé le <b class="rq">*</b></label><input type="date" id="d2_d" value="${today()}" min="${esc(r.date)}" max="${today()}"></div>` : ''));
  d2.k = k;
}
function openReem(r) {
  openD2('reem', r, ('Reporter le bon ' + (r.bt || '')).trim(), r.machine + ' · bon du ' + fr(r.date) + (r.prevu ? ' · prévu le ' + fr(r.prevu) : '') + ' · ' + trunc(r.description, 120),
    `<div class="full"><label for="d2_r">Pourquoi il n'a pas été fait ?</label><input id="d2_r" list="raisons" placeholder="ex : machine non disponible, pièce manquante"></div>`
    + `<div><label for="d2_d">Reporté au <b class="rq">*</b></label><input type="date" id="d2_d" value="${addD(today(), 1)}" min="${esc(r.date)}"></div>`
    + `<div><label for="d2_b">N° du bon (change-le si un nouveau bon est émis)</label><input id="d2_b" value="${esc(r.bt || '')}"></div>`);
}
$('#d2no').addEventListener('click', () => $('#dlg2').close());
$('#d2f').addEventListener('submit', async e => {
  e.preventDefault();
  const r = d2 && recs.get(d2.id); if (!r) { $('#dlg2').close(); return; }
  const d = $('#d2_d') ? $('#d2_d').value : '', err = t => { $('#d2err').textContent = t; };
  let n;
  if (d2.kind === 'close') {
    const a = $('#d2_a').value.trim();
    if (r.type === 'bon' && (!d || d > today() || d < r.date)) return err('Choisis la date du solde (entre le ' + fr(r.date) + " et aujourd'hui).");
    n = Object.assign({}, r, { [d2.k]: a }, r.type === 'bon' ? { etatBon: 'Soldé', dateSolde: d } : { statut: 'Clôturé' });
  } else {
    const why = $('#d2_r').value.trim(), b = $('#d2_b').value.trim() || r.bt || '';
    if (!d || d < r.date) return err('Choisis la nouvelle date prévue.');
    const line = fr(today()) + ' : prévu le ' + fr(r.prevu || r.date) + ', non réalisé' + (why ? ' (' + why + ')' : '') + ' – reporté au ' + fr(d) + (b !== (r.bt || '') ? ' sous le n° ' + b + ' (ancien n° ' + (r.bt || '–') + ')' : '');
    n = Object.assign({}, r, { prevu: d, bt: b, etatBon: 'Reporté', reemis: [r.reemis, line].filter(Boolean).join('\n') });
  }
  $('#d2ok').disabled = true;
  try { await put(n, r); $('#dlg2').close(); toast(d2.kind === 'reem' ? 'Bon reporté au ' + fr(d) : r.type === 'bon' ? 'Panne soldée' : 'Clôturé'); }
  catch (x) { err('Pas enregistré : ' + errMsg(x)); }
  finally { $('#d2ok').disabled = false; }
});

/* ---------- interventions en cours ---------- */
const IVT = ['bon', 'prev'];
const closedOn = r => r.dateSolde || String(r.updatedAt || '').slice(0, 10) || r.date;
function renderInterv() {
  const t = today(), f = ui.iv;
  $('#iv_m').innerHTML = '<option value="">Toutes</option>' + machineList().map(m => `<option${m === f.m ? ' selected' : ''}>${esc(m)}</option>`).join('');
  $('#iv_t').value = f.t;
  const base = all().filter(r => IVT.includes(r.type)), open = base.filter(isOpen);
  const B = open.filter(r => r.type === 'bon'), late = r => r.type === 'bon' && !!r.prevu && r.prevu < t;
  const done = base.filter(r => !isOpen(r) && closedOn(r) >= addD(t, -14)).sort((a, b) => closedOn(b).localeCompare(closedOn(a)));
  const K = [['Pannes ouvertes', B.length, B.length ? 'warn' : '', 'bon en cours ou reporté'], ['Pannes en retard', B.filter(late).length, B.some(late) ? 'hot' : '', 'date prévue dépassée'],
    ['Bons reportés', B.filter(r => nReem(r)).length, '', 'au moins une fois'], ['Préventifs non faits', open.filter(r => r.type === 'prev').length, ''],
    ['Pannes soldées', done.filter(r => r.type === 'bon' && closedOn(r) >= addD(t, -7)).length, '', 'ces 7 derniers jours']];
  $('#iv_k').innerHTML = K.map(([l, v, c, sub]) => `<div class="kpi ${c}"><b>${v}</b><span>${esc(l)}${sub ? ' · ' + esc(sub) : ''}</span></div>`).join('');
  const keep = r => (!f.t || r.type === f.t) && (!f.m || r.machine === f.m);
  const list = open.filter(keep).sort(byDate);
  const who = r => esc(trunc(r[T[r.type].resp] || r.intervenant, 60));
  const obj = r => esc(trunc(r.type === 'bon' ? r.description : subj(r), 140)) || '—';
  const typ = r => tag(r.type) + (r.bt ? ' <b>' + esc(r.bt) + '</b>' : '') + (r.typeInt ? '<br><span class="small mut">' + esc(r.typeInt) + '</span>' : '');
  $('#iv tbody').innerHTML = list.length ? list.map(r => `<tr><td>${typ(r)}</td><td>${esc(r.machine)}</td><td>${obj(r)}${thumb(r) ? '<div>' + thumb(r) + '</div>' : ''}</td><td>${fr(r.date)}${r.prevu ? `<br><span class="small${late(r) ? ' late' : ' mut'}">prévu ${fr(r.prevu)}</span>` : ''}</td><td class="n">${daysBetween(r.date, t)}</td><td>${who(r)}</td><td>${stat(r)}${late(r) ? '<br><span class="st o">en retard</span>' : ''}${nReem(r) ? `<br><span class="small mut">reporté ${nReem(r)}×</span>` : ''}</td><td class="ra"><div class="rb">${rowBtns(r, 1)}</div></td></tr>`).join('')
    : `<tr><td colspan="8" class="mut">${open.length ? 'Rien pour ces filtres.' : 'Aucune intervention en cours.'}</td></tr>`;
  const dl = done.filter(keep).slice(0, 60);
  $('#ivs tbody').innerHTML = dl.length ? dl.map(r => `<tr><td>${fr(closedOn(r))}</td><td>${typ(r)}</td><td>${esc(r.machine)}</td><td>${obj(r)}</td><td>${esc(trunc(r[CLOSEF[r.type]] || r.instructionTxt, 140))}${thumb(r) ? '<div>' + thumb(r) + '</div>' : ''}</td><td>${who(r)}</td><td class="ra"><div class="rb">${rowBtns(r, 1)}</div></td></tr>`).join('')
    : '<tr><td colspan="7" class="mut">Rien de soldé ou clôturé ces 14 derniers jours.</td></tr>';
  fillThumbs($('#v-interventions'));
}
$('#iv_t').addEventListener('input', e => { ui.iv.t = e.target.value; renderInterv(); });
$('#iv_m').addEventListener('input', e => { ui.iv.m = e.target.value; renderInterv(); });
$('#iv').addEventListener('click', rowClick);
$('#ivs').addEventListener('click', rowClick);

/* ---------- journal ---------- */
function renderJournal() {
  const f = ui.jf, q = f.q.toLowerCase();
  const ms = machineList();
  $('#j_type').innerHTML = '<option value="">Tous</option>' + TORDER.map(t => `<option value="${t}"${t === f.type ? ' selected' : ''}>${esc(T[t].plural)}</option>`).join('');
  $('#j_mach').innerHTML = '<option value="">Toutes</option>' + ms.map(m => `<option${m === f.mach ? ' selected' : ''}>${esc(m)}</option>`).join('');
  const list = all().filter(r => (!f.from || r.date >= f.from) && (!f.to || r.date <= f.to) && (!f.type || r.type === f.type) && (!f.mach || r.machine === f.mach)
    && (!f.stat || (f.stat === 'open') === isOpen(r)) && (!q || Object.values(r).join(' ').toLowerCase().includes(q))).sort((a, b) => byDate(b, a));
  const shown = list.slice(0, 400);
  $('#j_count').textContent = list.length + (list.length > 1 ? ' saisies' : ' saisie') + (list.length > shown.length ? ' (400 premières affichées)' : '');
  $('#jt tbody').innerHTML = shown.length ? shown.map(r => `<tr><td>${fr(r.date)}</td><td>${tag(r.type)}</td><td>${esc(r.machine)}</td><td>${esc(trunc(subj(r), 160))}</td><td class="n">${qty(r)}</td><td>${stat(r)}</td><td class="ra"><div class="rb">${rowBtns(r)}</div></td></tr>`).join('')
    : '<tr><td colspan="7" class="mut">Aucune saisie pour ces filtres.</td></tr>';
  fillThumbs($('#jt'));
  exportRows = list.map(r => ({ Date: fr(r.date), Type: T[r.type].label, Machine: r.machine, Description: subj(r), 'Durée / qté': qty(r), Statut: etatOf(r) }));
}
['j_from', 'j_to', 'j_type', 'j_mach', 'j_stat', 'j_q'].forEach(id => $('#' + id).addEventListener('input', e => { ui.jf[id.slice(2)] = e.target.value; renderJournal(); }));
$('#jt').addEventListener('click', rowClick);

/* ---------- tableau de bord ---------- */
function renderBoard() {
  const t = today(); let a, b, lab;
  if (ui.tb === 'm') { a = t.slice(0, 8) + '01'; b = monthEnd(+t.slice(0, 4), +t.slice(5, 7) - 1); lab = MOIS[+t.slice(5, 7) - 1] + ' ' + t.slice(0, 4); }
  else { a = ui.tb === 'pw' ? addD(monday(t), -7) : monday(t); b = addD(a, 6); lab = 'Semaine ' + isoWeek(a).w; }
  document.querySelectorAll('#tb_per button').forEach(x => x.setAttribute('aria-pressed', x.dataset.p === ui.tb));
  const st = stats(all().filter(r => r.date >= a && r.date <= b), S.machines), pp = prevPlan(planFor(S.machines), all(), a, b);
  $('#tb_lab').textContent = lab + ' · du ' + fr(a) + ' au ' + fr(b);
  const top = [...st.rows].sort((x, y) => y.pannes - x.pannes)[0];
  $('#tb_find').textContent = st.P.length ? st.P.length + ' panne' + (st.P.length > 1 ? 's' : '') + ', ' + top.m + ' en tête (' + top.pannes + ')'
    : st.N.length + st.X.length ? 'Aucune panne déclarée · ' + st.N.length + ' NC · ' + st.X.length + ' écart(s)' : 'Rien de déclaré sur cette période pour le moment';
  const K = [['Pannes', fmtN(st.P.length), 0, st.bonOuv + ' encore ouverte' + (st.bonOuv > 1 ? 's' : '')], ['Taux de défauts', tauxTxt(st.defNb, st.defBob), overObj(st.defNb, st.defBob, objScope(S.machines)), (st.defBob ? fmtN(st.defNb) + ' défauts / ' + fmtN(st.defBob) + ' bobines' : 'pas de suivi saisi') + (objScope(S.machines) ? ' · objectif ' + objTxt(objScope(S.machines)) : '')], ['NC majeurs', fmtN(st.ncMaj), st.ncMaj > 0, fmtN(st.qncMaj) + ' m'], ['NC mineurs', fmtN(st.ncMin), 0, fmtN(st.qncMin) + ' m' + (st.ncNon ? ' · ' + st.ncNon + ' sans gravité' : '')],
    ['Réclamations', fmtN(st.R.length)], ['Essais', fmtN(st.E.length)], ['Écarts tournée', fmtN(st.X.length), 0, st.ecOuv + ' ouvert' + (st.ecOuv > 1 ? 's' : '')],
    ['Préventif réalisé', pp.due ? pp.done + '/' + pp.due : '–', pp.due && pp.done < pp.due, pp.due ? pp.rate + ' % du planning à date' : 'rien de prévu à date']];
  $('#tb_k').innerHTML = K.map(([l, v, hot, sub]) => `<div class="kpi${hot ? ' hot' : ''}"><b>${esc(v)}</b><span>${esc(l)}${sub ? ' · ' + esc(sub) : ''}</span></div>`).join('');
  $('#tb_m tbody').innerHTML = st.rows.map(r => `<tr><td><b>${esc(r.m)}</b></td><td class="n">${r.pannes}${r.pOuv ? ' (' + r.pOuv + ')' : ''}</td><td class="n${overObj(r.defNb, r.defBob, objOf(r.m)) ? ' late' : ''}">${r.defBob ? tauxTxt(r.defNb, r.defBob) : '–'}</td><td class="n">${r.ncMaj || (r.nc ? 0 : '')}</td><td class="n">${r.ncMin || (r.nc ? 0 : '')}</td><td class="n">${fmtN(r.qnc)}</td><td class="n">${r.recl}</td><td class="n">${r.essais}</td><td class="n">${r.ecarts}${r.ecOuv ? ' (' + r.ecOuv + ')' : ''}</td><td class="n">${pp.of(r.m) || '–'}</td></tr>`).join('');
  const open = all().filter(isOpen).sort(byDate);
  $('#tb_oh').textContent = 'Actions ouvertes (' + open.length + ')';
  $('#tb_o tbody').innerHTML = open.length ? open.slice(0, 60).map(r => `<tr data-id="${esc(r.id)}"><td>${fr(r.date)}</td><td>${tag(r.type)}</td><td>${esc(r.machine)}</td><td><a href="#saisie" data-ed="${esc(r.id)}">${esc(trunc(subj(r), 120)) || '—'}</a></td><td>${esc(trunc(r[T[r.type].resp], 60))}</td><td${dueOf(r) && dueOf(r) < t ? ' class="late"' : ''}>${fr(dueOf(r))}</td><td class="n">${daysBetween(r.date, t)}</td></tr>`).join('')
    : '<tr><td colspan="7" class="mut">Aucune action ouverte.</td></tr>';
}
$('#tb_per').addEventListener('click', e => { const b = e.target.closest('[data-p]'); if (b) { ui.tb = b.dataset.p; renderBoard(); } });
$('#tb_o').addEventListener('click', e => { const a = e.target.closest('[data-ed]'); if (a) { e.preventDefault(); editRec(a.dataset.ed); } });

/* ---------- rapports ---------- */
function periodsFor(kind) {
  const out = [];
  if (kind === 'hebdo') { let m = monday(today()); for (let i = 0; i < 26; i++) { const p = periodOf('hebdo', m); out.push([m, p.label + ' · ' + fr(p.a).slice(0, 5) + ' → ' + fr(p.b)]); m = addD(m, -7); } }
  else { const d = new Date(); for (let i = 0; i < 13; i++) { const x = new Date(d.getFullYear(), d.getMonth() - i, 1), k = x.getFullYear() + '-' + pad(x.getMonth() + 1); out.push([k, periodOf('mensuel', k).label]); } }
  return out;
}
const curPer = () => periodOf(ui.rk, ui.rp);
/* file name part for the agent or zone of the report */
const fileTag = () => { if (LOCAL() || !ME) return ''; const t = ui.scope.startsWith('z:') ? 'Zone_' + ui.scope.slice(2) : ME.role === 'admin' && ui.scope === '*' ? 'Toutes_machines' : SC.agent; return t ? '_' + t.replace(/[^\w.-]+/g, '_') : ''; };
const source = per => ui.sample ? sampleRecords(per.b < today() ? per.b : today(), S.machines, planFor(S.machines)) : all();
function renderReport() {
  const ps = periodsFor(ui.rk);
  if (!ps.some(p => p[0] === ui.rp)) ui.rp = ps[0][0];
  document.querySelectorAll('#r_kind button').forEach(x => x.setAttribute('aria-pressed', x.dataset.k === ui.rk));
  $('#r_per').innerHTML = ps.map(([k, l]) => `<option value="${k}"${k === ui.rp ? ' selected' : ''}>${esc(l)}</option>`).join('');
  $('#r_sample').checked = ui.sample;
  const per = curPer(), list = source(per).filter(r => r.date >= per.a && r.date <= per.b);
  $('#r_counts').innerHTML = TORDER.map(t => `<div><b>${list.filter(r => r.type === t).length}</b><span>${esc(T[t].plural)}</span></div>`).join('');
  $('#r_plan').innerHTML = deckPlan(list, prevPlan(planFor(S.machines), [], per.a, per.b).list.length > 0, bonsOf(source(per), per.a, per.b), S.machines).map(x => `<li>${esc(x)}</li>`).join('');
}
$('#r_kind').addEventListener('click', e => { const b = e.target.closest('[data-k]'); if (b) { ui.rk = b.dataset.k; ui.rp = ''; renderReport(); } });
$('#r_per').addEventListener('change', e => { ui.rp = e.target.value; renderReport(); });
$('#r_sample').addEventListener('change', e => { ui.sample = e.target.checked; renderReport(); });
const rmsg = (t, bad) => { const e = $('#r_msg'); e.textContent = t; e.className = 'msg' + (bad ? ' bad' : ''); };
$('#r_ppt').addEventListener('click', async e => {
  const btn = e.currentTarget, per = curPer(), src = source(per);
  btn.disabled = true; rmsg('Préparation du PowerPoint…');
  try {
    const P = await lib('ppt');
    const sc = LOCAL() ? { agent: S.agent, zones: [] } : SC;
    const deck = buildDeck(P, { per, recs: src.filter(r => r.date >= per.a && r.date <= per.b), prev: src.filter(r => r.date >= per.pa && r.date <= per.pb), all: src, machines: S.machines, zones: sc.zones, plan: planFor(S.machines), logo: logoNow(), agent: sc.agent, entete: S.entete, objTaux: S.objTaux, objAgents: S.objAgents, agentOf: m => LOCAL() ? '' : agentOf(m) });
    const raw = await deck.write({ outputType: 'arraybuffer' });
    const blob = window.JSZip ? await zipNoDirs(window.JSZip, raw, 'blob') : new Blob([raw], { type: PPTX });
    const name = per.file + fileTag() + (ui.sample ? '_EXEMPLE' : '') + '.pptx';
    rmsg('Enregistrement de ' + name + '…');
    await saveFile(name, blob);
    rmsg(name + ' est prêt.');
  } catch (err) { rmsg(err && err.code === 'declined' ? 'Téléchargement annulé.' : 'PowerPoint non généré : ' + errMsg(err), !(err && err.code === 'declined')); }
  finally { btn.disabled = false; }
});
$('#r_xls').addEventListener('click', async e => {
  const btn = e.currentTarget, per = curPer(), src = source(per);
  btn.disabled = true; rmsg("Préparation de l'Excel…");
  try {
    const X = await lib('xls');
    const data = buildXlsx(X, src.filter(r => r.date >= per.a && r.date <= per.b), S.machines, m => objOf(m));
    const name = per.file.replace('Rapport', 'Suivi') + fileTag() + (ui.sample ? '_EXEMPLE' : '') + '.xlsx';
    await saveFile(name, new Blob([data], { type: XLSXT }));
    rmsg(name + ' est prêt.');
  } catch (err) { rmsg(err && err.code === 'declined' ? 'Téléchargement annulé.' : 'Excel non généré : ' + errMsg(err), !(err && err.code === 'declined')); }
  finally { btn.disabled = false; }
});

/* ---------- paramètres et sauvegarde ---------- */
function renderSettings(force) {
  if (!force && document.activeElement && document.activeElement.closest && document.activeElement.closest('#v-parametres')) return;
  const L = LOCAL(), A = isAdmin();
  $('#pa_compte').hidden = L; $('#pa_interv').hidden = L; $('#pa_zone').hidden = !A; $('#pa_base').hidden = L || !A; $('#pa_users').hidden = L || !A;
  $('#pa_agent').hidden = !L; $('#pa_mach').hidden = !L;
  $('#b_imp_l').hidden = false;
  if (!L && ME) { renderMe(); showMyInterv(true); }
  showMyPlan(true);
  $('#p_interv_l').textContent = L ? 'Intervenants maintenance, un par ligne' : "Intervenants par défaut, un par ligne (pour les agents qui n'ont pas encore leur propre liste)";
  if (!A) return;
  $('#p_agent').value = S.agent || '';
  $('#p_ent').value = S.entete || '';
  $('#p_obj').value = S.objTaux ? String(S.objTaux).replace('.', ',') : '';
  renderObjA();
  $('#p_mach').value = S.machines.join('\n');
  $('#p_interv').value = S.intervenants.join('\n');
  const ms = zoneMachines();
  renderPlan(ms);
  logoDraft = undefined; showLogo();
  if (force) $('#p_logo_msg').textContent = LOGO_MSG;
  if (!L) { $('#p_base').value = baseText(BASE); baseSummary(); renderUsers(); }
}
/* machines the zone settings apply to: the machine base (Firebase) or the list typed in demo mode */
const zoneMachines = () => LOCAL() ? S.machines : baseMachines();
/* the list shown in the forms: mine, or else the zone list */
const intervList = () => !LOCAL() && myI().length ? myI() : S.intervenants;
function showMyInterv(force) {
  const t = $('#me_interv'), m = $('#me_interv_msg');
  if (force || document.activeElement !== t) t.value = myI().join('\n');
  if (myiErr) { m.textContent = myiErr === 'rules' ? "Liste personnelle pas encore disponible : l'administrateur doit mettre à jour les règles Firebase." : 'Liste non disponible : ' + myiErr; m.className = 'msg bad'; }
  else if (!myI().length && !m.textContent) { m.textContent = S.intervenants.length ? 'Pour le moment, la liste par défaut de la zone est utilisée.' : ''; m.className = 'msg'; }
}
$('#me_interv_save').addEventListener('click', async e => {
  const b = e.currentTarget, m = $('#me_interv_msg'), iv = cleanNames($('#me_interv').value);
  b.disabled = true; m.className = 'msg'; m.textContent = 'Enregistrement…';
  try {
    await commit(fbWrite(x => x.set(prefRef(), { intervenants: iv, updatedAt: iso() }, { merge: true })));
    PREFS.set(ME.uid, Object.assign({}, myPrefs(), { intervenants: iv })); myiErr = ''; $('#me_interv').value = iv.join('\n');
    m.textContent = iv.length ? 'Liste enregistrée : ' + iv.length + ' intervenant' + (iv.length > 1 ? 's' : '') + '. Ils apparaissent dans tes saisies.' : 'Liste vide : la liste par défaut de la zone est utilisée.';
    if (!ui.edit) refreshForm();
  } catch (err) { m.textContent = 'Liste non enregistrée : ' + errMsg(err); m.className = 'msg bad'; }
  b.disabled = false;
});
function renderMe() {
  const P = planFor(ME.machines), J = p => JOURS[p.d - 1] + ' : ' + p.ms.join(p.one ? ' ou ' : ' et ');
  $('#me_info').innerHTML = `<p><b>${esc(ME.nom)}</b> · identifiant <b>${esc(ME.login)}</b> · ${ME.role === 'admin' ? 'administrateur' : 'agent technique'}</p>`
    + `<p>${ME.machines.length ? 'Mes machines : ' + esc(ME.machines.join(', ')) : ME.role === 'admin' ? 'Aucune machine à ton nom dans la base (tu vois toutes les machines comme administrateur).' : "Aucune machine à ton nom dans la base : demande à l'administrateur."}</p>`
    + (ME.machines.length && objScope(ME.machines) ? `<p>Mon objectif de taux de défauts : <b>${esc(objTxt(objScope(ME.machines)))}</b></p>` : '')
    + (P.length ? `<p class="mut small">Mes arrêts préventifs :</p><ul class="pv-ro">${P.map(p => `<li>${esc(J(p))}</li>`).join('')}</ul>` : '');
}
const LOGO_MSG = $('#p_logo_msg').textContent;
function showLogo() {
  const l = logoDraft !== undefined ? logoDraft || DEF_LG : logoNow(), i = $('#p_logo_img');
  i.hidden = !l; if (l) i.src = l.data; else i.src = 'img/logo.png';
  $('#p_logo_rm').hidden = logoDraft !== undefined ? !logoDraft : !S.logo;
  $('#hdLogo').src = S.logo ? S.logo.data : 'img/logo.png';
}
async function readLogo(file) {
  const img = await new Promise((ok, ko) => { const i = new Image(), u = URL.createObjectURL(file); i.onload = () => { URL.revokeObjectURL(u); ok(i); }; i.onerror = () => { URL.revokeObjectURL(u); ko(new Error("image non lue : choisis un PNG ou un JPEG")); }; i.src = u; });
  const k = Math.min(1, 600 / img.naturalWidth, 240 / img.naturalHeight), c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(img.naturalWidth * k)); c.height = Math.max(1, Math.round(img.naturalHeight * k));
  const g = c.getContext('2d'); g.drawImage(img, 0, 0, c.width, c.height);
  let data = c.toDataURL('image/png');
  if (data.length > 350000) { g.globalCompositeOperation = 'destination-over'; g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); data = c.toDataURL('image/jpeg', 0.85); }
  return { data, w: c.width, h: c.height };
}
/* built-in logo as a data URL (for the PowerPoint) */
async function loadDefLogo() {
  try {
    const b = await (await fetch('img/logo.png')).blob(), data = await blobURL(b);
    const i = await new Promise((ok, ko) => { const x = new Image(); x.onload = () => ok(x); x.onerror = ko; x.src = data; });
    DEF_LG = { data, w: i.naturalWidth, h: i.naturalHeight };
    if (isAdmin()) showLogo();
  } catch (e) { DEF_LG = null; }
}
$('#p_logo_in').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { logoDraft = await readLogo(f); showLogo(); $('#p_logo_msg').textContent = 'Logo prêt : clique sur « Enregistrer les paramètres » pour le garder.'; }
  catch (err) { $('#p_logo_msg').textContent = 'Logo non ajouté : ' + errMsg(err); }
});
$('#p_logo_rm').addEventListener('click', () => { logoDraft = null; showLogo(); $('#p_logo_msg').textContent = 'Retour au logo IMACAB : clique sur « Enregistrer les paramètres » pour confirmer.'; });
/* compact planning editor: per day the machines stopped, plus a list to add one */
function renderPlan(ms, plan = S.plan, tb = $('#p_plan')) {
  const P = normPlan(plan);
  tb.querySelector('tbody').innerHTML = JOURS.map((j, k) => {
    const p = P.find(x => x.d === k + 1) || { ms: [], one: false }, rest = ms.filter(m => !p.ms.includes(m));
    return `<tr><td><b>${j}</b></td><td><div class="chips" role="group" aria-label="Machines arrêtées le ${j}">${p.ms.map(m => `<label class="chip"><input type="checkbox" data-d="${k + 1}" value="${esc(m)}" checked><span>${esc(m)}</span></label>`).join('')}`
      + (rest.length ? `<select data-add="${k + 1}" aria-label="Ajouter une machine le ${j}"><option value="">+ Ajouter une machine</option>${rest.map(m => `<option>${esc(m)}</option>`).join('')}</select>` : '') + `</div></td>`
      + `<td><select data-one="${k + 1}" aria-label="Règle du ${j}"><option value="0">Toutes ensemble</option><option value="1"${p.one ? ' selected' : ''}>Une seule, au choix</option></select></td></tr>`;
  }).join('');
}
const readPlan = (raw, tb = $('#p_plan')) => JOURS.map((j, k) => {
  const ms = [...tb.querySelectorAll(`input[data-d="${k + 1}"]:checked`)].map(x => x.value), one = (tb.querySelector(`select[data-one="${k + 1}"]`) || {}).value === '1';
  return { d: k + 1, ms, one: one && (raw || ms.length > 1) };
}).filter(p => raw || p.ms.length);
const planMachines = () => LOCAL() ? [...new Set($('#p_mach').value.split('\n').map(x => x.trim()).filter(Boolean))] : baseMachines();
/* "+ Ajouter une machine" in a planning table */
const planAdd = (tb, machines) => tb.addEventListener('change', e => {
  if (tb.id === 'me_plan') planDirty = true;
  const d = +e.target.dataset.add; if (!d || !e.target.value) return;
  const P = readPlan(true, tb), g = P.find(x => x.d === d);
  g.ms.push(e.target.value);
  renderPlan(machines(), P, tb);
  const nx = tb.querySelector(`select[data-add="${d}"]`); if (nx) nx.focus();
});
planAdd($('#p_plan'), planMachines);
planAdd($('#me_plan'), () => ME ? ME.machines : []);
/* my planning (agent): his machines only; until he saves one, the zone planning applies */
function showMyPlan(force) {
  const box = $('#pa_myplan'), m = $('#me_plan_msg');
  box.hidden = LOCAL() || !ME || !ME.machines.length;
  if (box.hidden) return;
  const own = Array.isArray(myPrefs().plan);
  if (force || !planDirty) { renderPlan(ME.machines, own ? myPrefs().plan : planFor(ME.machines), $('#me_plan')); planDirty = false; }
  $('#me_plan_reset').hidden = !own;
  if (myiErr) { m.textContent = myiErr === 'rules' ? "Planning personnel pas encore disponible : l'administrateur doit mettre à jour les règles Firebase." : 'Planning non disponible : ' + myiErr; m.className = 'msg bad'; }
  else if (!m.dataset.keep) { m.textContent = own ? '' : "Pour le moment, c'est le planning par défaut de la zone. Modifie-le puis enregistre : il devient ton planning."; m.className = 'msg'; }
}
async function saveMyPlan(plan, btn, ok) {
  const m = $('#me_plan_msg');
  btn.disabled = true; m.className = 'msg'; m.textContent = 'Enregistrement…'; m.dataset.keep = '1';
  try {
    await commit(fbWrite(x => x.set(prefRef(), { plan: plan === null ? FB.deleteField() : plan, updatedAt: iso() }, { merge: true })));
    const p = Object.assign({}, myPrefs()); if (plan === null) delete p.plan; else p.plan = plan;
    PREFS.set(ME.uid, p); myiErr = ''; planDirty = false;
    m.textContent = ok; showMyPlan(true); renderMe(); renderData();
  } catch (err) { m.textContent = 'Planning non enregistré : ' + errMsg(err); m.className = 'msg bad'; }
  btn.disabled = false;
  setTimeout(() => { delete m.dataset.keep; }, 4000);
}
$('#me_plan_save').addEventListener('click', e => {
  const P = readPlan(false, $('#me_plan')).map(p => ({ d: p.d, ms: p.ms.filter(x => ME.machines.includes(x)), one: p.one })).filter(p => p.ms.length);
  saveMyPlan(P, e.currentTarget, P.length ? 'Planning enregistré : ' + P.map(p => JOURS[p.d - 1] + ' ' + p.ms.join(p.one ? ' ou ' : ' et ')).join(' · ') : 'Planning enregistré : aucun arrêt préventif.');
});
$('#me_plan_reset').addEventListener('click', e => saveMyPlan(null, e.currentTarget, 'Retour au planning par défaut de la zone.'));
/* new machine base: redraw the machine lists of the settings, keeping what is ticked */
function refreshZoneLists() {
  if (!isAdmin()) return;
  renderObjA(readObjA());
  const ms = zoneMachines();
  renderPlan(ms, $('#p_plan select') ? readPlan(true) : S.plan);
}
$('#p_mach').addEventListener('change', () => {
  const ms = [...new Set($('#p_mach').value.split('\n').map(x => x.trim()).filter(Boolean))];
  renderPlan(ms, readPlan(true));
});
$('#p_save').addEventListener('click', async () => {
  const L = LOCAL(), ms = L ? [...new Set($('#p_mach').value.split('\n').map(x => x.trim()).filter(Boolean))].slice(0, 60) : baseMachines();
  if (L && !ms.length) { toast('Ajoute au moins une machine', true); return; }
  const plan = readPlan().map(p => ({ ...p, ms: p.ms.filter(m => ms.includes(m)) })).map(p => ({ ...p, one: p.one && p.ms.length > 1 })).filter(p => p.ms.length);
  const iv = cleanNames($('#p_interv').value);
  const logo = logoDraft !== undefined ? logoDraft : S.logo;
  const zone = { entete: $('#p_ent').value.trim().slice(0, 120), plan, intervenants: iv, logo: logo || null, objTaux: cleanObj($('#p_obj').value), objAgents: L ? {} : readObjA() };
  const prev = S;
  try {
    if (L) { S = Object.assign({}, S, zone, { agent: $('#p_agent').value.trim().slice(0, 80), machines: ms }); lsSave(); }
    else { if (!ME || ME.role !== 'admin') throw new Error("seul l'administrateur peut changer ces paramètres"); await commit(fbWrite(b => b.set(FB.doc(fb.db, 'config/settings'), Object.assign(zone, { updatedAt: iso(), by: ME.nom })))); S = Object.assign({}, S, zone); }
    toast('Paramètres enregistrés'); renderSettings(true); refreshForm(); renderData();
  } catch (err) { S = prev; toast('Pas enregistré : ' + errMsg(err), true); }
});

/* ----- base machines (Zone, Agent, Machine) ----- */
const baseText = rows => rows.length ? 'Zone\tAgent Technique\tMachine\n' + rows.map(r => [r.z, r.a, r.m].join('\t')).join('\n') : '';
function baseSummary() {
  const res = parseBase($('#p_base').value), ag = [...new Set(res.rows.map(r => r.a))].sort();
  const acc = a => USERS.find(u => String(u.nom).toUpperCase() === a && u.actif !== false);
  $('#p_base_sum').innerHTML = !res.rows.length ? '<p class="mut">Aucune machine pour le moment.</p>'
    : `<p><b>${res.rows.length}</b> machines · <b>${ag.length}</b> agents · zones ${esc([...new Set(res.rows.map(r => r.z))].join(', '))}</p><ul>${ag.map(a => { const u = acc(a); return `<li><b>${esc(a)}</b> : ${res.rows.filter(r => r.a === a).length} machines · ${u ? `<span class="ok">compte ${esc(u.login)}</span>` : '<span class="warnt">pas encore de compte</span>'}</li>`; }).join('')}</ul>`
      + (res.skipped.length ? `<p class="mut small">Ignorées (sans agent) : ${esc(res.skipped.join(', '))}</p>` : '')
      + (res.dup.length ? `<p class="warnt small">Machine en double avec une autre zone ou un autre agent (la première ligne est gardée) : ${esc(res.dup.join(', '))}</p>` : '')
      + (res.bad.length ? `<p class="warnt small">Lignes non lues : ${esc(res.bad.join(', '))} (il faut 3 colonnes : Zone, Agent, Machine ; pas de « / » dans le nom)</p>` : '');
  const ags = [...new Set([...ag, ...BASE.map(b => b.a)].filter(Boolean))].sort();
  $('#agents').innerHTML = ags.map(a => `<option value="${esc(a)}">`).join('');
  return res;
}
$('#p_base').addEventListener('input', baseSummary);
$('#p_base_save').addEventListener('click', async () => {
  const res = baseSummary(), out = $('#p_base_msg');
  if (!res.rows.length) { out.textContent = 'Colle d’abord le tableau des machines.'; out.className = 'msg bad'; return; }
  const gone = baseMachines().filter(m => !res.rows.some(r => r.m === m)), lost = [...recs.values()].filter(r => gone.includes(r.machine)).length;
  const b = FB.writeBatch(fb.db);
  b.set(FB.doc(fb.db, 'config/base'), { rows: res.rows, updatedAt: iso(), by: ME.nom });
  let n = 0;
  USERS.forEach(u => { const ms = agentMachines(u.nom, res.rows); if (ms.join('|') !== cleanList(u.machines).join('|')) { b.update(FB.doc(fb.db, 'users', u.uid), { machines: ms }); n++; } });
  out.className = 'msg'; out.textContent = 'Enregistrement…';
  try {
    await commit(b);
    out.textContent = 'Base enregistrée : ' + res.rows.length + ' machines.' + (n ? ' Machines mises à jour pour ' + n + ' compte' + (n > 1 ? 's' : '') + '.' : '') + (lost ? ' Attention : ' + lost + ' saisie' + (lost > 1 ? 's' : '') + ' sur des machines retirées ne s’affichent plus (elles restent dans la base).' : '');
  } catch (err) { out.className = 'msg bad'; out.textContent = 'Pas enregistré : ' + errMsg(err); }
});

/* ----- comptes ----- */
function renderUsers() {
  if (!ME || ME.role !== 'admin') return;
  $('#u_t tbody').innerHTML = USERS.length ? USERS.map(u => { const ms = cleanList(u.machines); return `<tr><td><b>${esc(u.nom)}</b></td><td>${esc(u.login)}</td><td>${u.role === 'admin' ? 'Administrateur' : 'Agent'}</td><td><span class="ms" title="${esc(ms.join(', '))}">${ms.length ? ms.length + ' : ' + esc(trunc(ms.join(', '), 90)) : u.role === 'admin' ? 'toutes (admin)' : 'aucune'}</span></td><td>${u.actif === false ? '<span class="st o">Désactivé</span>' : '<span class="st c">Actif</span>'}</td><td class="ra"><button type="button" data-u="${esc(u.uid)}">Modifier</button></td></tr>`; }).join('')
    : '<tr><td colspan="6" class="mut">Aucun compte.</td></tr>';
  baseSummary(); userMs();
}
const userMs = () => { const n = $('#u_nom').value.trim().toUpperCase(), ms = agentMachines(n); $('#u_ms').textContent = n ? (ms.length ? 'Machines de ' + n + ' : ' + ms.join(', ') : 'Aucune machine à ce nom dans la base machines.') : ''; };
$('#u_nom').addEventListener('input', () => {
  userMs();
  const l = $('#u_login'); if (!l.dataset.touched) l.value = $('#u_nom').value.trim().toLowerCase().replace(/[^a-z0-9._-]+/g, '');
});
$('#u_login').addEventListener('input', e => { e.target.dataset.touched = '1'; });
$('#uf').addEventListener('submit', async e => {
  e.preventDefault();
  const nom = $('#u_nom').value.trim().toUpperCase().slice(0, 40), l = loginOf($('#u_login').value), pw = $('#u_pw').value, role = $('#u_role').value === 'admin' ? 'admin' : 'agent', out = $('#u_msg');
  const bad = t => { out.className = 'msg bad'; out.textContent = t; };
  if (!nom) return bad('Écris le nom de l’agent.');
  if (!LOGIN_RE.test(l)) return bad('Identifiant : 2 à 40 caractères, lettres sans accent, chiffres, point, tiret.');
  if (pwBad(pw, l)) return bad(pwBad(pw, l));
  const used = USERS.find(u => u.login === l && u.actif !== false);
  if (used && !confirm('L’identifiant « ' + l + ' » est déjà le compte de ' + used.nom + '.\nContinue seulement si tu as supprimé cet utilisateur dans la console Firebase (mot de passe oublié).\n\nRecréer ce compte ?')) return;
  const btn = $('#u_go'); btn.disabled = true; out.className = 'msg'; out.textContent = 'Création du compte…';
  let sec = null;
  try {
    /* a second Firebase instance creates the account without signing the administrator out */
    sec = FB.initializeApp(FBC, 'creation-' + Date.now());
    const sa = FB.initializeAuth(sec, { persistence: FB.inMemoryPersistence }), emu = window.SUIVI_EMULATORS;
    if (emu) FB.connectAuthEmulator(sa, emu.auth, { disableWarnings: true });
    let cred;
    try { cred = await FB.createUserWithEmailAndPassword(sa, emailOf(l), pw); }
    catch (x) {
      /* already in Firebase (added in the console because sign-up is closed, or created before): link it if the password is the same */
      const closed = x && x.code === 'auth/admin-restricted-operation';
      if (!closed && !(x && x.code === 'auth/email-already-in-use')) throw x;
      try { cred = await FB.signInWithEmailAndPassword(sa, emailOf(l), pw); }
      catch (y) { throw closed ? Object.assign(new Error(''), { code: 'closed' }) : x; }
    }
    const b = FB.writeBatch(fb.db);
    USERS.filter(u => u.login === l).forEach(u => b.delete(FB.doc(fb.db, 'users', u.uid)));
    b.set(FB.doc(fb.db, 'users', cred.user.uid), { login: l, nom, role, actif: true, machines: agentMachines(nom), createdAt: iso(), by: ME.nom });
    await commit(b);
    out.textContent = 'Compte créé : identifiant « ' + l + ' », mot de passe « ' + pw + ' ». Donne-les à ' + nom + '.';
    ['u_nom', 'u_login', 'u_pw'].forEach(id => { $('#' + id).value = ''; }); delete $('#u_login').dataset.touched; userMs();
  } catch (err) {
    bad(err && err.code === 'closed' ? 'La création de comptes est fermée dans Firebase (c’est plus sûr). Ajoute d’abord l’utilisateur dans la console Firebase : Authentication > Users > Add user, e-mail « ' + emailOf(l) + ' », mot de passe « ' + pw + ' ». Puis reclique sur « Créer le compte ».'
      : err && err.code === 'auth/email-already-in-use' ? 'Cet identifiant existe déjà dans Firebase avec un autre mot de passe. Mot de passe oublié : supprime l’utilisateur dans la console Firebase (Authentication), puis recrée le compte ici.' : 'Compte non créé : ' + authMsg(err));
  } finally { btn.disabled = false; if (sec) { FB.signOut(FB.getAuth(sec)).catch(() => {}); FB.deleteApp(sec).catch(() => {}); } }
});
let du = null;
$('#u_t').addEventListener('click', e => {
  const b = e.target.closest('[data-u]'); if (!b) return;
  const u = USERS.find(x => x.uid === b.dataset.u); if (!u) return;
  du = u; const self = u.uid === ME.uid;
  $('#dup').textContent = 'Identifiant : ' + u.login + (self ? ' (ton compte : rôle et état non modifiables ici)' : '');
  $('#du_nom').value = u.nom || ''; $('#du_role').value = u.role === 'admin' ? 'admin' : 'agent'; $('#du_on').checked = u.actif !== false;
  $('#du_role').disabled = $('#du_on').disabled = self; $('#duerr').textContent = '';
  const ms = () => { const m = agentMachines($('#du_nom').value); $('#du_ms').textContent = m.length ? 'Machines : ' + m.join(', ') : 'Aucune machine à ce nom dans la base.'; };
  $('#du_nom').oninput = ms; ms();
  $('#dlgU').showModal();
});
$('#duno').addEventListener('click', () => $('#dlgU').close());
$('#duf').addEventListener('submit', async e => {
  e.preventDefault(); if (!du) return;
  const self = du.uid === ME.uid, nom = $('#du_nom').value.trim().toUpperCase().slice(0, 40);
  if (!nom) { $('#duerr').textContent = 'Écris le nom de l’agent.'; return; }
  const v = { nom, machines: agentMachines(nom) };
  if (!self) { v.role = $('#du_role').value === 'admin' ? 'admin' : 'agent'; v.actif = $('#du_on').checked; }
  $('#duok').disabled = true;
  try { await commit(fbWrite(b => b.update(FB.doc(fb.db, 'users', du.uid), v))); $('#dlgU').close(); toast('Compte mis à jour'); }
  catch (err) { $('#duerr').textContent = 'Pas enregistré : ' + errMsg(err); }
  finally { $('#duok').disabled = false; }
});

/* ----- import des fichiers Excel du système (interventions, défauts par machine) ----- */
let sysPending = null;
/* the maintenance people of the imported bons go into the list of intervenants (zone list for the administrator, own list for an agent) */
const sysNames = list => [...new Set(list.filter(r => r.type === 'bon').flatMap(r => splitNames(r.intervenant)).map(n => n.replace(/\s+/g, ' ').trim().slice(0, 60)).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'fr'));
const curNames = () => !LOCAL() && ME && ME.role !== 'admin' && myI().length ? myI() : S.intervenants;
/* objective of the rate of défauts: the one of the agent technique of the machine, else the one of the zone */
const objOf = m => (!LOCAL() && S.objAgents[agentOf(m)]) || S.objTaux || 0;
const objScope = ms => { const a = [...new Set(ms.map(m => LOCAL() ? '' : agentOf(m)))]; return a.length === 1 && a[0] ? S.objAgents[a[0]] || S.objTaux || 0 : S.objTaux || 0; };
const overObj = (d, b, o) => !!o && b > 0 && tauxOf(d, b) > o;
/* settings: one objective per agent technique of the machine base */
const agentsBase = () => [...new Set(BASE.map(b => b.a).filter(Boolean))].sort();
function renderObjA(v = S.objAgents) {
  const ag = LOCAL() ? [] : agentsBase();
  $('#p_objA_w').hidden = !ag.length;
  $('#p_objA').innerHTML = ag.map(a => `<label class="oa"><span>${esc(a)}</span><input data-a="${esc(a)}" inputmode="decimal" autocomplete="off" value="${v[a] ? esc(String(v[a]).replace('.', ',')) : ''}" placeholder="zone"></label>`).join('');
}
const readObjA = () => Object.fromEntries([...document.querySelectorAll('#p_objA input')].map(i => [i.dataset.a, cleanObj(i.value)]).filter(x => x[1] !== ''));
const agentOf = m => (BASE.find(b => b.m === m) || {}).a || '';
$('#sys_in').addEventListener('change', async e => {
  const files = [...e.target.files].slice(0, 10), out = $('#sys_msg'), prev = $('#sys_prev'); e.target.value = '';
  out.className = 'msg'; out.textContent = 'Lecture des fichiers…'; prev.innerHTML = ''; $('#sys_go').hidden = true; sysPending = null;
  try {
    const JSZip = await lib('zip'), found = [];
    for (const f of files) {
      if (f.size > 20e6) throw new Error(f.name + ' : fichier trop lourd');
      let res;
      try { res = sysParse(await readXlsx(JSZip, await f.arrayBuffer())); } catch (x) { throw new Error(f.name + ' : pas un fichier Excel .xlsx lisible'); }
      res.filter(r => r.kind).forEach(r => found.push(Object.assign({ file: f.name }, r)));
    }
    if (!found.length) throw new Error('aucun tableau reconnu (« Intervention - intervenant » ou « Indicateur défauts par machine »)');
    const match = machineMatcher(LOCAL() ? S.machines : ME.role === 'admin' ? baseMachines() : ME.machines), keep = [], away = new Map();
    found.forEach(g => g.recs.forEach(r => { const m = match(r.machine); if (!m || !canWrite(m)) { const k = r.machine || '(sans machine)'; away.set(k, (away.get(k) || 0) + 1); } else keep.push(Object.assign({}, r, { machine: m })); }));
    const nb = t => keep.filter(r => r.type === t).length, per = new Map();
    keep.forEach(r => { const a = LOCAL() ? '' : agentOf(r.machine) || '(sans agent)'; const o = per.get(a) || { bon: 0, defm: 0 }; o[r.type]++; per.set(a, o); });
    const dates = a => { const d = a.map(r => r.date).sort(); return d.length ? ' du ' + fr(d[0]) + ' au ' + fr(d[d.length - 1]) : ''; };
    const awayL = [...away].sort((a, b) => b[1] - a[1]);
    prev.innerHTML = '<ul>' + found.map(g => `<li>${esc(g.file)} : ${g.kind === 'interventions' ? `<b>${fmtN(g.recs.length)}</b> bons d'intervention` : `<b>${fmtN(g.recs.length)}</b> jours de défauts (${esc([...new Set(g.recs.map(r => r.machine))].join(', '))})`}${esc(dates(g.recs))}</li>`).join('') + '</ul>'
      + `<p>À importer${LOCAL() ? '' : ME.role === 'admin' ? ' (machines de la base)' : ' (tes machines)'} : <b>${fmtN(nb('bon'))}</b> pannes et <b>${fmtN(nb('defm'))}</b> jours de défauts.</p>`
      + (LOCAL() || per.size < 2 ? '' : '<ul>' + [...per].sort().map(([a, o]) => `<li><b>${esc(a)}</b> : ${o.bon} pannes · ${o.defm} jours de défauts</li>`).join('') + '</ul>')
      + (awayL.length ? `<p class="mut small">Ignorées (machine hors ${LOCAL() || ME.role === 'admin' ? 'base' : 'de ton compte'}) : ${fmtN(awayL.reduce((s, x) => s + x[1], 0))} lignes, machines ${esc(awayL.slice(0, 15).map(x => x[0]).join(', '))}${awayL.length > 15 ? ' et ' + (awayL.length - 15) + ' autres' : ''}.</p>` : '');
    if (!keep.length) { out.textContent = 'Rien à importer pour ' + (LOCAL() || ME.role === 'admin' ? 'les machines de la base.' : 'tes machines.'); return; }
    const nn = sysNames(keep), nw = nn.filter(n => !curNames().includes(n));
    if (nn.length) prev.insertAdjacentHTML('beforeend', `<p>Intervenants maintenance trouvés : <b>${nn.length}</b>${nw.length ? `, dont <b>${nw.length}</b> à ajouter à ${LOCAL() || ME.role === 'admin' ? 'la liste de la zone' : 'ta liste'}` : ', déjà tous dans la liste'}.</p>`);
    sysPending = keep; out.textContent = ''; $('#sys_go').hidden = false; $('#sys_go').textContent = 'Importer ' + fmtN(keep.length) + ' saisies';
  } catch (err) { out.className = 'msg bad'; out.textContent = 'Import impossible : ' + errMsg(err); }
});
$('#sys_go').addEventListener('click', async e => {
  const list = sysPending, out = $('#sys_msg'), btn = e.currentTarget; if (!list) return;
  btn.disabled = true; out.className = 'msg'; out.textContent = 'Lecture des saisies déjà enregistrées…';
  try {
    /* entries already saved: those on screen, and the month documents concerned (also those not on screen) */
    const ex = new Map();
    recs.forEach((r, id) => { if (canWrite(r.machine)) ex.set(id, r); });
    if (!LOCAL()) {
      const pairs = [...new Set(list.map(r => r.machine + '|' + r.date.slice(0, 7)))];
      for (let i = 0; i < pairs.length; i += 20) await Promise.all(pairs.slice(i, i + 20).map(async k => {
        const [m, ym] = k.split('|'), d = await FB.getDoc(monthRef(m, ym));
        Object.entries(d.exists() ? d.data().r || {} : {}).forEach(([id, x]) => { const s = ID_RE.test(id) && safeRec(x); if (s) ex.set(id, normalize(Object.assign(s, { id, machine: m }))); });
      }));
    }
    /* keep the old entries and update them; a duplicate (same N° BT on the same machine, same day of défauts) is merged into the oldest and taken away */
    const P = sysPlan(list.map(r => Object.assign({}, r)), [...ex.values()].map(r => Object.assign({}, r))), now = iso(), who = ME ? ME.nom : '';
    P.put.forEach(n => { const o = ex.get(n.id); n.createdAt = (o && o.createdAt) || n.createdAt || now; n.by = (o && o.by) || n.by || who; n.updatedAt = now; n.updatedBy = who; });
    if (LOCAL()) { P.del.forEach(d => recs.delete(d.id)); P.put.forEach(n => recs.set(n.id, n)); lsSave(); renderData(); }
    else {
      const ops = [...P.put.map(n => b => b.set(monthRef(n.machine, n.date), { r: { [n.id]: cleanRec(n) } }, { mergeFields: [new FB.FieldPath('r', n.id)] })),
        ...P.del.map(d => b => { b.update(monthRef(d.machine, d.date), new FB.FieldPath('r', d.id), FB.deleteField()); if (d.photo && d.photo.startsWith('F:')) b.delete(FB.doc(fb.db, 'photos', d.photo.slice(2))); })];
      for (let i = 0; i < ops.length; i += 200) { out.textContent = 'Importation… ' + Math.min(i + 200, ops.length) + '/' + ops.length; const b = FB.writeBatch(fb.db); ops.slice(i, i + 200).forEach(f => f(b)); await commit(b); }
    }
    /* intervenants: add the new names to the list */
    const cur = curNames(), nw = sysNames(list).filter(n => !cur.includes(n));
    let ni = '';
    if (nw.length) {
      const L2 = [...cur, ...nw];
      try {
        if (LOCAL()) { S.intervenants = L2.slice(0, 150); lsSave(); }
        else if (ME.role === 'admin') { await commit(fbWrite(b => b.set(FB.doc(fb.db, 'config/settings'), { intervenants: L2.slice(0, 150), updatedAt: iso() }, { merge: true }))); S.intervenants = L2.slice(0, 150); }
        else { await commit(fbWrite(b => b.set(prefRef(), { intervenants: L2.slice(0, 60), updatedAt: iso() }, { merge: true }))); PREFS.set(ME.uid, Object.assign({}, myPrefs(), { intervenants: L2.slice(0, 60) })); }
        ni = ' ' + nw.length + ' intervenant(s) ajouté(s) à ' + (LOCAL() || ME.role === 'admin' ? 'la liste de la zone' : 'ta liste') + '.';
        refreshForm();
      } catch (x) { ni = ' Intervenants non ajoutés : ' + errMsg(x) + '.'; }
    }
    out.textContent = `Import terminé : ${P.add} nouvelle(s) saisie(s), ${P.upd} mise(s) à jour, ${P.same} déjà à jour, ${P.dup} doublon(s) supprimé(s).` + ni;
    sysPending = null; btn.hidden = true;
  } catch (err) { out.className = 'msg bad'; out.textContent = 'Import interrompu : ' + errMsg(err) + ' (tu peux relancer, rien ne sera doublé).'; }
  btn.disabled = false;
});

/* ----- mon compte : mot de passe ----- */
$('#pwf').addEventListener('submit', async e => {
  e.preventDefault();
  const o = $('#pw_old').value, n = $('#pw_new').value, out = $('#pw_msg'), bad = t => { out.className = 'msg bad'; out.textContent = t; };
  if (!o || !n) return bad('Remplis les trois champs.');
  if (pwBad(n, ME && ME.login)) return bad('Nouveau m' + pwBad(n, ME && ME.login).slice(1));
  if (n !== $('#pw_new2').value) return bad('Les deux nouveaux mots de passe ne sont pas pareils.');
  $('#pw_go').disabled = true; out.className = 'msg'; out.textContent = 'Changement…';
  try {
    const u = fb.auth.currentUser;
    await FB.reauthenticateWithCredential(u, FB.EmailAuthProvider.credential(u.email, o));
    await FB.updatePassword(u, n);
    ['pw_old', 'pw_new', 'pw_new2'].forEach(id => { $('#' + id).value = ''; });
    out.textContent = 'Mot de passe changé.';
  } catch (err) { bad('Pas changé : ' + authMsg(err)); }
  finally { $('#pw_go').disabled = false; }
});

/* ----- sauvegarde ----- */
$('#b_json').addEventListener('click', async () => {
  const list = all(), name = 'Sauvegarde_suivi_technique_' + (ME ? ME.login.replace(/[^\w.-]+/g, '_') + '_' : '') + today() + '.json';
  try { await saveFile(name, new Blob([JSON.stringify({ app: 'suivi-technique', v: 2, exportedAt: iso(), by: ME ? ME.nom : '', settings: S, records: list }, null, 1)], { type: 'application/json' })); $('#b_msg').textContent = name + ' est prêt (' + list.length + ' saisies).'; }
  catch (err) { $('#b_msg').textContent = 'Sauvegarde impossible : ' + errMsg(err); }
});
$('#b_imp').addEventListener('change', async e => {
  const file = e.target.files[0]; e.target.value = '';
  if (!file) return;
  const out = $('#b_msg');
  let d;
  try { d = JSON.parse(await file.text()); } catch (err) { out.textContent = "Ce fichier n'est pas une sauvegarde valide."; return; }
  const list = Array.isArray(d && d.records) ? d.records : null;
  if (!list) { out.textContent = "Ce fichier n'est pas une sauvegarde de cette application."; return; }
  const y1 = new Date().getFullYear(), known = LOCAL() ? null : new Set(visMachines()), ren = new Map(), out_ = [], away = new Set();
  let upd = 0, skip = 0;
  for (const x of list) {
    const r0 = x && typeof x === 'object' ? fromPanne(Object.assign({}, x)) : x; /* old 'panne' records become pannes with their bon */
    if (!r0 || typeof r0 !== 'object' || !isType(r0.type) || !/^[\w-]{3,40}$/.test(String(r0.id)) || !/^\d{4}-\d{2}-\d{2}$/.test(String(r0.date)) || +r0.date.slice(0, 4) < Y0 || +r0.date.slice(0, 4) > y1) { skip++; continue; }
    const r = { id: String(r0.id), type: r0.type, createdAt: String(r0.createdAt || ''), updatedAt: String(r0.updatedAt || '') };
    allFields(r.type).forEach(f => { if (r0[f.k] !== undefined && r0[f.k] !== null) r[f.k] = String(r0[f.k]).slice(0, f.t === 'defl' ? 40000 : 2000); });
    if (r0.by) r.by = String(r0.by).slice(0, 60);
    if (r.photo && !r.photo.startsWith('F:') && !LOCAL()) r.photo = '';
    const m0 = String(r.machine || '').trim(), m = ALIAS[m0] && (!known || known.has(ALIAS[m0])) && !(known && known.has(m0)) ? ALIAS[m0] : m0;
    if (m !== m0) ren.set(m0 + ' → ' + m, (ren.get(m0 + ' → ' + m) || 0) + 1);
    r.machine = m;
    if (!m || (known && !canWrite(m))) { away.add(m || '(sans machine)'); skip++; continue; }
    const cur = recs.get(r.id);
    if (cur && String(cur.updatedAt || '') >= r.updatedAt) { skip++; continue; }
    if (cur && (cur.machine !== r.machine || cur.date.slice(0, 7) !== r.date.slice(0, 7))) { skip++; continue; }
    if (cur) upd++;
    out_.push(r);
  }
  out.textContent = 'Import en cours (' + out_.length + ' saisies)…';
  try {
    await putMany(out_);
    out.textContent = `Import terminé : ${out_.length - upd} ajoutée(s), ${upd} mise(s) à jour, ${skip} ignorée(s).` + (ren.size ? ' Renommées : ' + [...ren].map(([k, n]) => k + ' (' + n + ')').join(', ') + '.' : '') + (away.size ? ' Machines hors de ton compte : ' + [...away].join(', ') + '.' : '');
  } catch (err) { out.textContent = 'Import interrompu : ' + errMsg(err); }
});

/* ---------- connexion ---------- */
const AUTH_T = { 'auth/invalid-credential': 'Identifiant ou mot de passe incorrect.', 'auth/wrong-password': 'Mot de passe incorrect.', 'auth/user-not-found': 'Identifiant inconnu.', 'auth/invalid-email': 'Identifiant non valide.',
  'auth/too-many-requests': "Trop d'essais : attends quelques minutes.", 'auth/network-request-failed': 'Pas de connexion internet.', 'auth/user-disabled': 'Compte désactivé.', 'auth/weak-password': 'Mot de passe trop faible : 8 caractères minimum, lettres et chiffres.',
  'auth/email-already-in-use': 'Cet identifiant existe déjà.', 'auth/admin-restricted-operation': 'La création de comptes est fermée dans Firebase.', 'auth/requires-recent-login': 'Reconnecte-toi puis recommence.', 'auth/missing-password': 'Écris le mot de passe.',
  'auth/operation-not-allowed': "La connexion par mot de passe n'est pas activée dans Firebase (Authentication > Sign-in method > Adresse e-mail/Mot de passe).",
  'auth/configuration-not-found': "Firebase Authentication n'est pas encore activé dans le projet (Authentication > Commencer)." };
const authMsg = e => AUTH_T[e && e.code] || errMsg(e);
$('#lf').addEventListener('submit', async e => {
  e.preventDefault();
  const l = loginOf($('#l_id').value), pw = $('#l_pw').value, err = $('#authErr');
  if (!l || !pw) { err.textContent = 'Écris ton identifiant et ton mot de passe.'; return; }
  $('#l_go').disabled = true; err.textContent = '';
  try {
    await FB.setPersistence(fb.auth, $('#l_keep').checked ? FB.indexedDBLocalPersistence : FB.browserSessionPersistence);
    await FB.signInWithEmailAndPassword(fb.auth, emailOf(l), pw); $('#l_pw').value = '';
  }
  catch (x) { err.textContent = authMsg(x); }
  finally { $('#l_go').disabled = false; }
});
$('#sf').addEventListener('submit', async e => {
  e.preventDefault();
  const nom = $('#s_nom').value.trim().toUpperCase().slice(0, 40), l = loginOf($('#s_id').value), pw = $('#s_pw').value, err = $('#authErr');
  if (!nom) { err.textContent = 'Écris ton nom.'; return; }
  if (!LOGIN_RE.test(l)) { err.textContent = 'Identifiant : 2 à 40 caractères, lettres sans accent, chiffres, point, tiret.'; return; }
  if (pwBad(pw, l)) { err.textContent = pwBad(pw, l); return; }
  if (pw !== $('#s_pw2').value) { err.textContent = 'Les deux mots de passe ne sont pas pareils.'; return; }
  $('#s_go').disabled = true; err.textContent = 'Création…';
  try {
    let cred;
    try { cred = await FB.createUserWithEmailAndPassword(fb.auth, emailOf(l), pw); }
    catch (x) { if (x && x.code === 'auth/email-already-in-use') cred = await FB.signInWithEmailAndPassword(fb.auth, emailOf(l), pw); else throw x; }
    const uid = cred.user.uid;
    await FB.writeBatch(fb.db).set(FB.doc(fb.db, 'users', uid), { login: l, nom, role: 'admin', actif: true, machines: [], createdAt: iso() })
      .set(FB.doc(fb.db, 'config/setup'), { owner: uid, at: iso() }).commit();
    err.textContent = '';
    location.hash = '#parametres';
  } catch (x) {
    err.textContent = (x && /permission/.test(x.code || '') ? "Installation refusée par la base : vérifie que les règles Firestore du guide sont publiées, ou l'installation est déjà faite." : 'Compte non créé : ' + authMsg(x));
  } finally { $('#s_go').disabled = false; }
});
$('#logout').addEventListener('click', () => { if (LOCAL()) { localStorage.removeItem('suiviTechnique.demoOn'); location.reload(); } else FB.signOut(fb.auth); });
$('#npOut').addEventListener('click', () => FB.signOut(fb.auth));
$('#demoGo').addEventListener('click', startLocal);
$('#scope').addEventListener('change', e => { ui.scope = e.target.value; ui.scopeAuto = false; ui.iv.m = ''; ui.jf.mach = ''; applyScope(); refreshForm(); renderData(); });

/* ---------- navigation and boot ---------- */
function renderData() {
  if (ui.view === 'saisie') renderDay();
  if (ui.view === 'interventions') renderInterv();
  if (ui.view === 'journal') renderJournal();
  if (ui.view === 'tableau') renderBoard();
  if (ui.view === 'rapports') renderReport();
}
const signedIn = () => LOCAL() || !!ME;
function show() {
  const h = location.hash.slice(1);
  ui.view = VIEWS.includes(h) ? h : 'saisie';
  if (!signedIn()) return;
  VIEWS.forEach(v => { $('#v-' + v).hidden = v !== ui.view; });
  document.querySelectorAll('#tabs a').forEach(a => { if (a.getAttribute('href') === '#' + ui.view) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
  if (ui.view === 'parametres') renderSettings();
  renderData();
}
function renderAll() { if (!signedIn()) return; renderSettings(); if (!ui.edit) refreshForm(); show(); }
addEventListener('hashchange', show);
['from', 'to', 'stat', 'q'].forEach(k => { $('#j_' + k).value = ui.jf[k]; });
/* ---------- Android application and offline start ---------- */
async function checkApk() {
  try {
    const v = await (await fetch('apk/version.json', { cache: 'no-store' })).json();
    $('#apk_info').textContent = 'Version de l\'application Android : ' + v.name + (APK ? ' · installée sur ce téléphone : ' + APK.versionName() : '');
    if (APK && +v.code > +APK.version()) $('#apkUp').hidden = false;
  } catch (e) { /* no network: checked next time */ }
}
checkApk();
$('#ios_url').textContent = location.origin + location.pathname.replace(/index\.html$/, '');
if ('serviceWorker' in navigator && (location.protocol === 'https:' || ['127.0.0.1', 'localhost'].includes(location.hostname))) navigator.serviceWorker.register('sw.js').catch(() => {});
loadDefLogo();
if (FBC) { setMode('wait'); fbInit(); }
else if (localStorage.getItem('suiviTechnique.demoOn')) startLocal();
else { setMode('auth'); showAuth('config'); }
}
