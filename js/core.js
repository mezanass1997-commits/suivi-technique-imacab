/* ===== core: schema, dates, stats, PowerPoint + Excel builders (no DOM) ===== */
const POSTES = ['Matin', 'Après-midi', 'Nuit'];
const STATUTS = ['Ouvert', 'En cours', 'Clôturé'];
/* demo mode only (no Firebase): the machines of the first agent who used the app */
const DEF_MACHINES = ['MONOSIL', 'MONOSIL2', 'RL1600', 'DR TWISTER', 'DR TWISTER 2', 'TROESTER3', 'ZONE FÛTS SILANE'];
/* names used by the first version of the app -> names of the IMACAB machine base */
const ALIAS = { 'MONOSIL1': 'MONOSIL', 'DRUM TWISTER 1': 'DR TWISTER', 'DRUM TWISTER 2': 'DR TWISTER 2' };
const JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche'];
/* weekly preventive plan, by day: ms = machines stopped that day; one = only one of them, chosen on the day (never together) */
const DEF_PLAN = [{ d: 1, ms: ['MONOSIL', 'MONOSIL2'], one: true }, { d: 2, ms: ['MONOSIL', 'MONOSIL2'], one: true }, { d: 3, ms: ['RL1600'], one: false }, { d: 4, ms: ['DR TWISTER', 'DR TWISTER 2'], one: false }];
const OLD_DEF = 'MONOSIL1:1|MONOSIL2:2|RL1600:3|DRUM TWISTER 1:4|DRUM TWISTER 2:4';
const normPlan = v => {
  if (!Array.isArray(v)) return DEF_PLAN.map(p => ({ ...p, ms: [...p.ms] }));
  if (v.some(p => p && Array.isArray(p.ms))) return v.filter(p => p && +p.d >= 1 && +p.d <= 7 && Array.isArray(p.ms))
    .map(p => { const ms = [...new Set(p.ms.filter(m => typeof m === 'string' && m).map(m => ALIAS[m] || m))]; return { d: +p.d, ms, one: !!p.one && ms.length > 1 }; }).filter(p => p.ms.length);
  /* older format, one day per machine: [{m, d}] */
  const old = v.filter(p => p && typeof p.m === 'string' && +p.d >= 1 && +p.d <= 7);
  if (old.map(p => p.m + ':' + p.d).sort().join('|') === OLD_DEF.split('|').sort().join('|')) return normPlan(null);
  const out = [];
  old.forEach(p => { const m = ALIAS[p.m] || p.m; let g = out.find(x => x.d === +p.d); if (!g) out.push(g = { d: +p.d, ms: [], one: false }); if (!g.ms.includes(m)) g.ms.push(m); });
  return out.sort((a, b) => a.d - b.d);
};
const PREV_OK = /^(Réalisé|Partiel)/;
/* suivi des NC : mineure ou majeure, chacune comptée à part */
const GRAV_NC = ['Mineur', 'Majeur'];
/* panne : type d'intervention et état du bon de travail */
const TYPES_INT = ['Curative', 'Amélioration', 'Adap TR', 'Prév plan', 'Prév non plan', 'Conso', 'Courbe'];
const ETATS_BON = ['En cours', 'Reporté', 'Soldé'];
/* états des premières versions -> états actuels ('Annulé' reste tel quel sur les anciennes saisies) */
const OLD_ETAT = { 'Émis': 'En cours', 'Réémis': 'Reporté' };
const NATURES = ['Mécanique', 'Électrique', 'Automatisme / variateur', 'Pneumatique', 'Hydraulique', 'Thermique / chauffe', 'Process', 'Outillage', 'Utilités (air, eau, vapeur)', 'Chaudronnerie', 'Autre'];

const T = {
  /* défauts par machine : total des défauts / total des bobines du jour = taux (ce ne sont pas des NC) */
  defm: { label: 'Défauts', plural: 'Défauts', saved: 'Défauts enregistrés', m: 1, color: '#7c3aed', resp: '', noStat: 1, f: [
    { k: 'nbBobines', l: 'Total des bobines', t: 'num', req: 1 },
    { k: 'nbDefauts', l: 'Total des défauts', t: 'num', req: 1 },
    { k: 'taux', l: 'Taux de défauts (%)', t: 'num', ro: 1 },
    { k: 'details', l: 'Détail des défauts : une ligne par défaut (une bobine peut avoir plusieurs défauts)', t: 'defl' },
    { k: 'observations', l: 'Observations', t: 'area' }] },
  nc: { label: 'Suivi des NC', plural: 'Suivi des NC', m: 1, color: '#d97706', resp: '', f: [
    { k: 'of', l: 'OF', t: 'text' },
    { k: 'article', l: 'Article', t: 'text' },
    { k: 'touret', l: 'N° touret / bobine', t: 'text' },
    { k: 'defaut', l: 'Type de défaut', t: 'select', o: ['Spark / claquage', 'Diamètre hors tolérance', 'Épaisseur isolant / gaine', 'Excentricité / centrage', 'Aspect surface', 'Bulles / porosité', 'Réticulation (silane)', 'Marquage', 'Pas / assemblage', 'Rupture conducteur / fil', 'Bobinage / trancannage', 'Longueur / métrage', 'Autre'] },
    { k: 'gravite', l: 'Gravité du défaut', t: 'select', o: GRAV_NC, req: 1 },
    { k: 'description', l: 'Description du défaut', t: 'area', req: 1 },
    { k: 'position', l: 'Position du défaut (m)', t: 'text' },
    { k: 'quantite', l: 'Quantité NC (m)', t: 'num' },
    { k: 'dechet', l: 'Déchet (kg)', t: 'num' },
    { k: 'decision', l: 'Décision', t: 'select', o: ['En attente Qualité', 'Recoupe / récupération', 'Retouche', 'Dérogation', 'Déclassement', 'Rebut / déchet'] },
    { k: 'cause', l: 'Cause', t: 'area' },
    { k: 'action', l: 'Action corrective', t: 'area' },
    { k: 'photo', l: 'Photo', t: 'photo' }] },
  recl: { label: 'Réclamation', plural: 'Réclamations', color: '#be185d', resp: 'responsable', f: [
    { k: 'origine', l: 'Origine', t: 'select', o: ['Client externe', 'Interne (poste aval)', 'Qualité / audit'] },
    { k: 'client', l: 'Client / service émetteur', t: 'text' },
    { k: 'ref', l: 'N° réclamation', t: 'text' },
    { k: 'article', l: 'Article', t: 'text' },
    { k: 'of', l: 'OF', t: 'text' },
    { k: 'description', l: 'Objet de la réclamation', t: 'area', req: 1 },
    { k: 'quantite', l: 'Quantité concernée (m)', t: 'num' },
    { k: 'gravite', l: 'Gravité', t: 'select', o: ['Mineure', 'Majeure', 'Critique'] },
    { k: 'cause', l: 'Analyse des causes', t: 'area' },
    { k: 'action', l: 'Action corrective / préventive', t: 'area' },
    { k: 'responsable', l: 'Responsable action', t: 'text' },
    { k: 'echeance', l: 'Échéance', t: 'date' },
    { k: 'photo', l: 'Photo', t: 'photo' }] },
  essai: { label: 'Essai', plural: 'Essais', m: 1, color: '#0369a1', resp: 'demandeur', f: [
    { k: 'ref', l: "N° demande d'essai / dérogation", t: 'text' },
    { k: 'demandeur', l: 'Demandeur', t: 'text' },
    { k: 'objet', l: "Objet de l'essai", t: 'select', o: ['Nouvel article', 'Nouvelle matière', 'Nouveaux paramètres', 'Outillage / filière', 'Dérogation', 'Autre'] },
    { k: 'article', l: 'Article', t: 'text' },
    { k: 'description', l: 'Description / paramètres testés', t: 'area', req: 1 },
    { k: 'resultat', l: 'Résultat', t: 'select', o: ['En cours', 'Conforme', 'Non conforme', 'À refaire'] },
    { k: 'observations', l: 'Observations', t: 'area' }] },
  ecart: { label: 'Écart tournée', plural: 'Écarts tournée', m: 1, color: '#4d7c0f', resp: 'responsable', f: [
    { k: 'heure', l: 'Heure', t: 'time' },
    { k: 'categorie', l: "Catégorie d'écart", t: 'select', o: ['Sécurité / EPI', 'Check-list 2e niveau', 'Paramètres process', 'Autocontrôle', 'Consignes / standard de poste', '5S / propreté', 'Qualité produit', 'Matière / consommables', 'Stockage / fuite produit chimique', 'Autre'] },
    { k: 'description', l: 'Écart constaté', t: 'area', req: 1 },
    { k: 'actionImm', l: 'Action immédiate', t: 'area' },
    { k: 'responsable', l: 'Responsable', t: 'text' },
    { k: 'echeance', l: 'Échéance', t: 'date' },
    { k: 'photo', l: 'Photo', t: 'photo' }] },
  prev: { label: 'Arrêt préventif', plural: 'Arrêts préventifs', m: 1, color: '#0f766e', resp: 'intervenant', f: [
    { k: 'arret', l: 'La machine a été arrêtée pour le préventif ?', t: 'select', o: ['Oui', 'Non'], req: 1 },
    { k: 'realise', l: 'Préventif fait ?', t: 'select', o: ['Réalisé', 'Partiellement réalisé', 'Non réalisé'], req: 1, when: ['arret', 'Oui'] },
    { k: 'debut', l: 'Début arrêt', t: 'time', when: ['arret', 'Oui'] },
    { k: 'fin', l: 'Fin arrêt', t: 'time', when: ['arret', 'Oui'] },
    { k: 'duree', l: "Durée d'arrêt (min)", t: 'num', when: ['arret', 'Oui'] },
    { k: 'description', l: 'Travaux réalisés', t: 'area', when: ['arret', 'Oui'] },
    { k: 'instruction', l: 'Instruction temporaire appliquée ?', t: 'select', o: ['Oui', 'Non'], req: 1, when: ['arret', 'Non'] },
    { k: 'instructionTxt', l: 'Instruction temporaire / mesures prises', t: 'area', when: ['arret', 'Non'], ph: 'ex : surveillance renforcée du roulement, graissage manuel, contrôle température chaque 2 h' },
    { k: 'raison', l: 'Raison (machine non arrêtée / préventif non fait)', t: 'text', ph: 'ex : commande urgente, pièce manquante' },
    { k: 'anomalies', l: 'Anomalies constatées / travaux à programmer', t: 'area' },
    { k: 'intervenant', l: 'Intervenant(s)', t: 'people' },
    { k: 'bt', l: 'N° bon de travail / OT', t: 'text' }] },
  /* a panne and its bon de travail are one record (type key 'bon', kept for the data already saved) */
  bon: { label: 'Panne', plural: 'Pannes', color: '#dc2626', resp: 'intervenant', noStat: 1, dateL: 'Date de création du bon', f: [
    { k: 'bt', l: 'N° bon de travail', t: 'text', req: 1 },
    { k: 'typeInt', l: "Type d'intervention", t: 'select', o: TYPES_INT, req: 1 },
    { k: 'nature', l: 'Nature de la panne', t: 'select', o: NATURES },
    { k: 'priorite', l: 'Priorité', t: 'select', o: ['Urgente', 'Normale', 'Planifiable'] },
    { k: 'description', l: 'Description de la panne', t: 'area', req: 1 },
    { k: 'etatBon', l: 'État du bon', t: 'select', o: ETATS_BON, req: 1 },
    { k: 'prevu', l: 'Prévu pour le', t: 'date' },
    { k: 'action', l: 'Action réalisée', t: 'area' },
    { k: 'dateSolde', l: 'Soldé le', t: 'date', req: 1, when: ['etatBon', 'Soldé'] },
    { k: 'intervenant', l: 'Intervenant(s)', t: 'people' },
    { k: 'reemis', l: 'Historique des reports', t: 'area', ph: 'Rempli par le bouton « Reporter » (onglet Interventions)' },
    { k: 'photo', l: 'Photo', t: 'photo' }] }
};
const TORDER = ['bon', 'prev', 'defm', 'nc', 'recl', 'essai', 'ecart'];
const COMMON = [
  { k: 'date', l: 'Date', t: 'date', req: 1 },
  { k: 'poste', l: 'Poste', t: 'select', o: POSTES },
  { k: 'machine', l: 'Machine / zone', t: 'machine', req: 1 }];
const STATF = { k: 'statut', l: 'Statut', t: 'select', o: STATUTS };
const allFields = t => [...COMMON.map(f => f.k === 'date' && T[t].dateL ? Object.assign({}, f, { l: T[t].dateL }) : f), ...T[t].f, ...(T[t].noStat ? [] : [STATF])];
/* a field with when:[k, v] is only asked when field k has value v */
const shown = (f, v) => !f.when || (v[f.when[0]] || '') === f.when[1];
/* a 'panne' record of the first versions becomes a panne with its bon: statut -> état du bon, organe and cause go into the description */
const PANNE_ETAT = { 'Ouvert': 'En cours', 'En cours': 'En cours', 'Clôturé': 'Soldé' };
const fromPanne = r => {
  if (!r || r.type !== 'panne') return r;
  const add = [r.organe && 'Organe : ' + r.organe, r.cause && 'Cause : ' + r.cause].filter(Boolean);
  r.type = 'bon';
  r.etatBon = PANNE_ETAT[r.statut] || 'En cours';
  if (r.etatBon === 'Soldé' && !r.dateSolde) r.dateSolde = r.date;
  if (add.length) r.description = [r.description, ...add].filter(Boolean).join('\n');
  delete r.organe; delete r.cause; delete r.mes;
  return r;
};
/* the status of a work order follows its state */
/* a record read from the database, a backup or this browser: keep only text fields with simple names,
   well-formed dates and times, a known type. Anything else is dropped, so a bad entry can't break or inject into the page. */
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const DATE_K = ['date', 'echeance', 'prevu', 'dateSolde', 'dateReception'], TIME_K = ['heure', 'debut', 'fin'];
const isType = t => TORDER.includes(t);
const safeRec = raw => {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const o = {};
  for (const k of Object.keys(raw)) {
    if (!/^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(k)) continue;
    let v = raw[k];
    if (typeof v === 'number' && isFinite(v)) v = String(v);
    if (typeof v !== 'string') continue;
    v = v.slice(0, k === 'details' ? 40000 : 10000);
    if (DATE_K.includes(k) && !DATE_RE.test(v)) v = '';
    if (TIME_K.includes(k) && !/^\d{2}:\d{2}(:\d{2})?$/.test(v)) v = '';
    o[k] = v;
  }
  if (o.photo && !/^[LF]:[A-Za-z0-9_-]{1,100}$/.test(o.photo)) delete o.photo;
  return (isType(o.type) || o.type === 'panne') && o.date ? o : null;
};
const normalize = r => { fromPanne(r); if (r.type === 'defm') { const t = tauxOf(num(r.nbDefauts), num(r.nbBobines)); r.taux = t === null ? '' : String(t); } if (r.type === 'bon') { r.etatBon = OLD_ETAT[r.etatBon] || r.etatBon || 'En cours'; } if (r.type === 'bon') r.statut = /^(Soldé|Annulé)/.test(r.etatBon || '') ? 'Clôturé' : r.etatBon === 'En cours' ? 'En cours' : 'Ouvert'; return r; };
const prevDone = r => r.arret !== 'Non' && PREV_OK.test(r.realise || '');
const prevEtat = r => r.arret === 'Non' ? (r.instruction === 'Oui' ? 'Non arrêtée · instruction temp.' : 'Non arrêtée · sans instruction') : r.realise || 'Saisi';
const nReem = r => String(r.reemis || '').split('\n').filter(x => x.trim()).length;
const etatOf = r => r.type === 'defm' ? tauxTxt(num(r.nbDefauts), num(r.nbBobines)) : r.type === 'bon' ? r.etatBon || 'En cours' : r.type === 'prev' && r.statut !== 'Clôturé' ? prevEtat(r) : r.statut || '';
const bonsOf = (all, a, b) => all.filter(r => r.type === 'bon' && r.date <= b && (r.date >= a || isOpen(r) || (r.dateSolde && r.dateSolde >= a)));
const dueOf = r => r.echeance || (r.type === 'bon' && isOpen(r) ? r.prevu : '') || '';

/* dates (local, never UTC) */
const pad = n => String(n).padStart(2, '0');
const ds = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const pd = s => { const [a, b, c] = s.split('-').map(Number); return new Date(a, b - 1, c); };
const addD = (s, n) => { const d = pd(s); d.setDate(d.getDate() + n); return ds(d); };
const today = () => ds(new Date());
const fr = s => DATE_RE.test(String(s ?? '').slice(0, 10)) ? s.slice(8, 10) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4) : '';
const monday = s => addD(s, -((pd(s).getDay() + 6) % 7));
const isoWeek = s => {
  const t = pd(monday(s)); t.setDate(t.getDate() + 3);
  const y = t.getFullYear(), f = pd(monday(y + '-01-04'));
  return { y, w: 1 + Math.round((t - f) / 6048e5 - 3 / 7) };
};
const MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
const monthEnd = (y, m) => ds(new Date(y, m + 1, 0));
const daysBetween = (a, b) => Math.round((pd(b) - pd(a)) / 864e5);

/* numbers */
const num = v => { const x = parseFloat(String(v ?? '').replace(',', '.')); return isFinite(x) ? x : 0; };
const fmtN = n => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
const fmtH = m => { m = Math.round(m); return m < 60 ? m + ' min' : Math.floor(m / 60) + ' h ' + pad(m % 60); };
const isOpen = r => r.type === 'defm' ? false : r.statut !== 'Clôturé';
const sum = (a, k) => a.reduce((s, r) => s + num(r[k]), 0);
/* détail des défauts : [{ a: article, b: n° bobine, t: type de défaut, m: métrage, o: opérateur }], gardé en texte JSON */
const DEFL_K = [['a', 'Article', 60], ['b', 'N° bobine', 40], ['t', 'Type de défaut', 60], ['m', 'Métrage (m)', 12], ['o', 'Opérateur', 40]];
const defLines = v => { let a; try { a = JSON.parse(v || '[]'); } catch (e) { return []; }
  return Array.isArray(a) ? a.filter(x => x && typeof x === 'object').slice(0, 200).map(x => Object.fromEntries(DEFL_K.map(([k, , n]) => [k, (typeof x[k] === 'string' || typeof x[k] === 'number' ? String(x[k]) : '').trim().slice(0, n)]))) : []; };
const defTypes = lines => countBy(lines, 't').map(([t, n]) => t + (n > 1 ? ' ×' + n : '')).join(' · ');
/* taux de défauts en % (défauts ÷ bobines), une décimale */
const tauxOf = (d, b) => b > 0 ? Math.round(d / b * 1000) / 10 : null;
const tauxTxt = (d, b) => b > 0 ? String(tauxOf(d, b)).replace('.', ',') + ' %' : '–';
/* objective of the rate of défauts (%), set by the administrator */
const cleanObj = v => { const x = num(v); return x > 0 && x <= 100 ? Math.round(x * 100) / 100 : ''; };
const objTxt = o => String(o).replace('.', ',') + ' %';
/* objectives by agent technique: { 'A.NOM': 2 } */
const cleanObjMap = v => v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).map(([k, x]) => [String(k).trim().toUpperCase().slice(0, 40), cleanObj(x)]).filter(([k, x]) => k && x !== '').slice(0, 100)) : {};
const countBy = (a, k) => { const m = new Map(); a.forEach(r => { const v = r[k] || 'Non renseigné'; m.set(v, (m.get(v) || 0) + 1); }); return [...m].sort((x, y) => y[1] - x[1]); };
const subj = r => r.type === 'bon' ? [r.bt && 'BT ' + r.bt, r.description].filter(Boolean).join(' : ')
  : r.type === 'defm' ? [fmtN(num(r.nbDefauts)) + ' défauts / ' + fmtN(num(r.nbBobines)) + ' bobines', defTypes(defLines(r.details)), r.observations].filter(Boolean).join(' – ')
  : r.type === 'nc' ? [r.gravite && 'NC ' + r.gravite.toLowerCase(), r.description].filter(Boolean).join(' : ')
  : r.type === 'prev' ? r.description || [r.arret === 'Non' ? 'Machine non arrêtée' + (r.instruction === 'Oui' ? ', instruction temporaire' : ', sans instruction temporaire') : 'Préventif ' + (r.realise || '').toLowerCase(), r.instructionTxt, r.raison].filter(Boolean).join(' – ')
  : r.description || '';
const trunc = (s, n) => { s = String(s ?? '').replace(/\s+/g, ' ').trim(); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
const byDate = (a, b) => (a.date + (a.debut || a.heure || '')).localeCompare(b.date + (b.debut || b.heure || ''));

function stats(recs, machines) {
  const ms = [...machines];
  recs.forEach(r => { if (r.machine && !ms.includes(r.machine)) ms.push(r.machine); });
  const of = t => recs.filter(r => r.type === t);
  const D = of('defm'), P = of('bon'), N = of('nc'), R = of('recl'), E = of('essai'), X = of('ecart'), Q = of('prev'), B = P;
  const maj = a => a.filter(r => r.gravite === 'Majeur'), mnr = a => a.filter(r => r.gravite === 'Mineur');
  const row = m => {
    const f = a => a.filter(r => r.machine === m), p = f(P);
    return { m, pannes: p.length, pOuv: p.filter(isOpen).length, defBob: sum(f(D), 'nbBobines'), defNb: sum(f(D), 'nbDefauts'), nc: f(N).length, qnc: sum(f(N), 'quantite'), ncMaj: maj(f(N)).length, ncMin: mnr(f(N)).length,
      recl: f(R).length, essais: f(E).length, ecarts: f(X).length, ecOuv: f(X).filter(isOpen).length,
      prev: f(Q).length, prevMin: sum(f(Q), 'duree') };
  };
  return { D, defBob: sum(D, 'nbBobines'), defNb: sum(D, 'nbDefauts'), P, N, R, E, X, Q, B, bonOuv: B.filter(isOpen).length, prevMin: sum(Q, 'duree'), qnc: sum(N, 'quantite'), dechet: sum(N, 'dechet'),
    ncMaj: maj(N).length, ncMin: mnr(N).length, ncNon: N.length - maj(N).length - mnr(N).length, qncMaj: sum(maj(N), 'quantite'), qncMin: sum(mnr(N), 'quantite'),
    ecOuv: X.filter(isOpen).length, rows: ms.map(row) };
}

/* planned preventive stops of a period, matched with the entries of the same week */
function prevPlan(plan, recs, a, b) {
  const t = today(), P = normPlan(plan), list = [], used = new Set();
  /* whole weeks, so a day's slot sees the entries of the other days of its week */
  for (let w = monday(a); w <= b; w = addD(w, 7)) {
    const slots = [];
    for (let i = 0; i < 7; i++) { const x = addD(w, i); P.filter(p => p.d === i + 1).forEach(p => (p.one ? [p.ms] : p.ms.map(m => [m])).forEach(ms => slots.push({ date: x, ms, rec: null }))); }
    const pool = recs.filter(r => r.type === 'prev' && monday(r.date) === w).sort(byDate);
    const take = (o, f) => { const r = pool.find(r => !used.has(r.id) && o.ms.includes(r.machine) && f(r)); if (r) { used.add(r.id); o.rec = r; } };
    [r => prevDone(r), () => true].forEach(f => slots.forEach(o => o.rec || take(o, r => r.date === o.date && f(r))));
    [r => prevDone(r), () => true].forEach(f => slots.forEach(o => o.rec || take(o, f)));
    slots.filter(o => o.date >= a && o.date <= b).forEach(o => { const r = o.rec;
      list.push({ date: o.date, m: r ? r.machine : o.ms.join(' ou '), ms: o.ms, one: o.ms.length > 1, rec: r, done: !!r && prevDone(r), due: o.date <= t, etat: r ? prevEtat(r) : o.date <= t ? 'Non saisi' : 'À venir' }); });
  }
  const extra = recs.filter(r => r.type === 'prev' && r.date >= a && r.date <= b && !used.has(r.id));
  const due = list.filter(o => o.due).length, done = list.filter(o => o.done).length, nonArr = list.filter(o => o.rec && o.rec.arret === 'Non').length;
  const of = m => { const l = list.filter(o => o.due && (o.rec ? o.rec.machine === m : o.ms.length === 1 && o.ms[0] === m)); return l.length ? l.filter(o => o.done).length + '/' + l.length : ''; };
  return { list, extra, due, done, nonArr, rate: due ? Math.round(100 * done / due) : null, of };
}

/* report periods */
function periodOf(kind, key) {
  if (kind === 'hebdo') {
    const a = key, b = addD(a, 6), w = isoWeek(a), pa = addD(a, -7), pw = isoWeek(pa);
    return { kind, a, b, pa, pb: addD(a, -1), short: 'S' + w.w, prevShort: 'S' + pw.w,
      label: 'Semaine ' + w.w + ' · ' + w.y, range: 'du ' + fr(a) + ' au ' + fr(b), file: 'Rapport_agent_technique_S' + pad(w.w) + '_' + w.y };
  }
  const [y, m] = key.split('-').map(Number), a = key + '-01', b = monthEnd(y, m - 1);
  const pdx = new Date(y, m - 2, 1), pa = ds(pdx), pb = monthEnd(pdx.getFullYear(), pdx.getMonth());
  const name = MOIS[m - 1];
  return { kind, a, b, pa, pb, short: name + ' ' + y, prevShort: MOIS[pdx.getMonth()],
    label: name[0].toUpperCase() + name.slice(1) + ' ' + y, range: 'du ' + fr(a) + ' au ' + fr(b), file: 'Rapport_agent_technique_' + y + '-' + pad(m) };
}
function weeksOf(per) {
  const out = []; let w = monday(per.a);
  const t = today();
  while (w <= per.b && w <= t) { out.push({ a: w < per.a ? per.a : w, b: addD(w, 6) > per.b ? per.b : addD(w, 6), lab: 'S' + isoWeek(w).w }); w = addD(w, 7); }
  return out;
}

/* what the deck will contain, for the preview list */
function deckPlan(recs, hasPrev, bons, machines) {
  const st = stats(recs, machines || []), B = Array.isArray(bons) ? bons : [], out = ['Couverture', 'Synthèse et tableau par machine'];
  if (st.P.length) out.push('Pareto des pannes (par machine, par nature)');
  if (st.D.length) out.push('Taux de défauts (total des défauts ÷ total des bobines), par agent technique avec son objectif');
  if (hasPrev || st.Q.length) out.push('Arrêts préventifs : prévu / réalisé');
  const ms = st.rows.filter(r => r.defBob || r.pannes || r.nc || r.recl || r.essais || r.ecarts || r.prev || B.some(b => b.machine === r.m)).map(r => r.m);
  if (ms.length) out.push('Puis chaque machine (' + ms.length + ') : ' + ms.join(', ') + ' · résumé, évolution, Pareto, pannes, défauts, NC, réclamations, écarts et plan d\'actions');
  return out;
}

/* ===== PowerPoint (PptxGenJS) ===== */
function buildDeck(PptxGenJS, c) {
  /* c: {per, recs, prev, all, machines, agent, entete} */
  /* IMACAB report palette (same as the Gemba Walk reports) */
  const INK = '0F172A', NV = '2E2A86', BL = '1D64C9', LT = 'EEF6FF', MU = '64748B', LN = 'CBD5E1', SO = 'F8FAFC', WH = 'FFFFFF', BR = 'DC2626', GR = '16A34A', AM = 'F59E0B', AMT = 'B45309', F = 'Calibri', W = 13.333;
  const logo = c.logo && c.logo.data && c.logo.w && c.logo.h ? c.logo : null, logoData = logo ? String(logo.data).replace(/^data:/, '') : '';
  /* objective of the rate of défauts: the one of the agent technique of the machine, else the one of the zone */
  const OBJ = num(c.objTaux) > 0 ? num(c.objTaux) : 0, OA = cleanObjMap(c.objAgents), agentOfM = typeof c.agentOf === 'function' ? m => c.agentOf(m) || '' : () => '';
  const objAg = a => OA[a] || OBJ, objM = m => objAg(agentOfM(m));
  const overO = (d, b, o) => o > 0 && b > 0 && tauxOf(d, b) > o, obTxt = o => o ? ' · obj. ' + objTxt(o) : '';
  const per = c.per, st = stats(c.recs, c.machines), pv = stats(c.prev, c.machines), pp = prevPlan(c.plan, c.all, per.a, per.b);
  /* agents of the report (machines with défauts) and the objective of the whole report */
  const AGD = [...new Set(st.rows.filter(r => r.defBob > 0).map(r => agentOfM(r.m)))], OBJR = AGD.length === 1 ? objAg(AGD[0]) : OBJ;
  /* pannes followed in the report: bon issued in the period, closed in it, or still open at its end */
  const BN = bonsOf(c.all, per.a, per.b), bOuv = BN.filter(isOpen).length, bRem = BN.filter(r => isOpen(r) && nReem(r)).length;
  const clean = s => String(s || '').replace(/&/g, 'et');
  const p = new PptxGenJS();
  p.layout = 'LAYOUT_WIDE';
  p.theme = { headFontFace: F, bodyFontFace: F };
  p.author = clean(c.agent) || 'Agent technique';
  p.title = "Rapport d'agent technique " + per.label;
  const footer = clean([c.entete, "Rapport d'agent technique", per.label].filter(Boolean).join(' · '));
  const lw = logo ? Math.min(1.9, logo.w / logo.h * 0.55) : 0;
  p.defineSlideMaster({ title: 'CONTENU', background: { color: WH }, margin: [0.5, 0.5, 0.6, 0.5],
    objects: [
      { rect: { x: 0, y: 0, w: W, h: 0.09, fill: { color: BL } } },
      { rect: { x: 0, y: 7.08, w: W, h: 0.42, fill: { color: SO } } },
      { text: { text: footer, options: { x: 0.6, y: 7.1, w: 10, h: 0.38, fontSize: 10, color: MU, fontFace: F, margin: 0, valign: 'middle' } } },
      ...(logo ? [{ image: { x: W - 0.6 - lw, y: 0.3, w: lw, h: 0.55, data: logoData } }] : []),
      { placeholder: { options: { name: 'title', type: 'title', x: 0.6, y: 0.28, w: logo ? 11.9 - lw : 12.13, h: 0.62, fontSize: 24, bold: true, color: NV, fontFace: F, valign: 'middle', align: 'left', margin: 0 }, text: '' } }],
    slideNumber: { x: W - 1.1, y: 7.12, w: 0.6, h: 0.32, fontSize: 10, color: MU, fontFace: F, align: 'right' } });
  p.defineSlideMaster({ title: 'COUVERTURE', background: { color: NV } });

  const secs = new Set();
  const S = (title, sec, sub) => {
    if (!secs.has(sec)) { p.addSection({ title: sec }); secs.add(sec); }
    const s = p.addSlide({ masterName: 'CONTENU', sectionTitle: sec });
    s.addText(title, { placeholder: 'title' });
    s.addText(sub || sec + '  ·  ' + per.label + ' · ' + per.range, { x: 0.6, y: 0.88, w: 10.2, h: 0.36, fontFace: F, fontSize: 13, color: MU, margin: 0, valign: 'top' });
    return s;
  };
  const tx = (s, text, o) => s.addText(text, Object.assign({ fontFace: F, color: INK, isTextBox: true, margin: 0, valign: 'top' }, o));
  const card = (s, x, y, w, h, fill, line) => s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: line, width: 0.75 } });
  const chart = (s, labels, series, o) => s.addChart(p.charts.BAR, series.map((v, i) => ({ name: (o.names || [])[i] || o.title, labels, values: v })), Object.assign({
    x: o.x, y: o.y, w: o.w, h: o.h, barDir: o.dir || 'bar', barGrouping: o.stack ? 'stacked' : 'clustered',
    showTitle: true, title: o.title, titleFontSize: 14, titleColor: INK, titleFontFace: F,
    showValue: true, dataLabelPosition: o.stack ? 'ctr' : 'outEnd', dataLabelFontSize: 11, dataLabelColor: o.stack ? WH : INK, dataLabelFontFace: F, dataLabelFormatCode: '#,##0;;;',
    catAxisLabelColor: INK, catAxisLabelFontSize: 11, catAxisLabelFontFace: F, catAxisLineShow: false,
    catAxisOrientation: (o.dir || 'bar') === 'bar' ? 'maxMin' : 'minMax',
    valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' },
    showLegend: series.length > 1, legendPos: 'b', legendFontSize: 11, legendFontFace: F, legendColor: INK,
    chartColors: o.colors || [BL], barGapWidthPct: labels.length * series.length <= 3 ? 180 : labels.length <= 5 ? 90 : 55 }, o.extra || {}));
  const cellFill = i => ({ color: i % 2 ? SO : WH });
  const table = (s, head, rows, colW0, o = {}) => {
    const tw = o.w ?? 12.13, cs = colW0.reduce((a, b) => a + b, 0), colW = colW0.map(x => Math.round(x * tw / cs * 1000) / 1000);
    const H = head.map(h => ({ text: h, options: { bold: true, color: WH, fill: { color: NV }, fontSize: 11 } }));
    const R = rows.map((r, i) => r.map(v => (v && typeof v === 'object') ? { text: String(v.text ?? ''), options: Object.assign({ fill: cellFill(i) }, v.o || {}) } : { text: String(v ?? ''), options: { fill: cellFill(i) } }));
    s.addTable([H, ...R], { x: o.x ?? 0.6, y: o.y ?? 1.45, w: o.w ?? 12.13, colW, fontSize: o.fs || 10.5, fontFace: F, color: INK,
      border: { type: 'solid', pt: 0.5, color: LN }, valign: 'middle', margin: [0.04, 0.08, 0.04, 0.08], rowH: o.rowH || 0.32, autoPage: false });
  };
  /* fill each slide by estimated row height (10.5 pt text, wraps by column width) */
  const rowH = (r, colW) => Math.max(0.3, Math.max(...r.map((v, i) => {
    const t = String(v && typeof v === 'object' ? v.text ?? '' : v ?? ''), cpl = Math.max(4, Math.floor((colW[i] - 0.16) * 72 / 5.4));
    return Math.ceil(Math.max(1, t.length) / cpl);
  })) * 0.16 + 0.09);
  const paged = (title, sec, head, rows, colW, room = 5.3) => {
    let i = 0, first = true, last = null;
    while (i < rows.length) {
      let h = 0.4, j = i;
      while (j < rows.length && (j === i || h + rowH(rows[j], colW) <= room)) h += rowH(rows[j++], colW);
      table(last = S(first ? title : title + ' (suite)', sec), head, rows.slice(i, j), colW);
      i = j; first = false;
    }
    return last;
  };
  const st_ = r => ({ text: r.statut || 'Ouvert', o: isOpen(r) ? { color: r.statut === 'En cours' ? AMT : BR, bold: true } : { color: GR } });
  const pct = (a, b) => b ? Math.round(100 * a / b) : 0;
  const plural = (n, s, pl) => fmtN(n) + ' ' + (n > 1 ? (pl || s + 's') : s);

  /* 1. cover */
  {
    const s = p.addSlide({ masterName: 'COUVERTURE' }), pale = 'A5B4FC';
    s.addShape(p.shapes.RECTANGLE, { x: 0, y: 0, w: 0.25, h: 7.5, fill: { color: BL }, line: { color: BL } });
    if (logo) {
      const iw = Math.min(3.4, logo.w / logo.h);
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.9, y: 0.7, w: iw + 0.5, h: 1.4, rectRadius: 0.12, fill: { color: WH }, line: { color: WH } });
      s.addImage({ data: logoData, x: 1.15, y: 0.9, w: iw, h: 1 });
    } else if (c.entete) tx(s, clean(c.entete), { x: 0.9, y: 0.9, w: 11.5, h: 0.5, fontSize: 18, bold: true, color: 'E0E7FF' });
    tx(s, per.kind === 'hebdo' ? 'Rapport hebdomadaire' : 'Rapport mensuel', { x: 0.9, y: 2.4, w: 11.5, h: 0.45, fontSize: 18, bold: true, color: pale });
    tx(s, "Rapport d'agent technique", { x: 0.9, y: 2.82, w: 11.5, h: 0.9, fontSize: 44, bold: true, color: WH });
    tx(s, per.label + ' · ' + per.range, { x: 0.9, y: 3.72, w: 11.5, h: 0.55, fontSize: 24, color: 'C7D2FE' });
    [[fmtN(st.P.length), plural(st.P.length, 'panne').replace(/^\S+ /, '')], [fmtN(st.N.length), 'NC'], [fmtN(bOuv), bOuv > 1 ? 'pannes encore ouvertes' : 'panne encore ouverte'], [fmtN(st.X.length), st.X.length > 1 ? 'écarts de tournée' : 'écart de tournée']]
      .forEach(([v, l], i) => {
        tx(s, v, { x: 0.9 + i * 2.95, y: 4.55, w: 2.8, h: 0.75, fontSize: 36, bold: true, color: WH });
        tx(s, l, { x: 0.9 + i * 2.95, y: 5.3, w: 2.8, h: 0.4, fontSize: 14, color: 'E0E7FF' });
      });
    const zs = [...new Set(c.zones || [])];
    tx(s, c.machines.length <= 8 ? c.machines.join(' · ') : plural(c.machines.length, 'machine') + (zs.length ? ' · zone' + (zs.length > 1 ? 's ' : ' ') + zs.join(', ') : ''), { x: 0.9, y: 6.05, w: 11.5, h: 0.35, fontSize: 12, color: pale });
    tx(s, clean([logo && c.entete, 'Établi par : ' + (c.agent || '……………') + ', agent technique', 'édité le ' + fr(today())].filter(Boolean).join(' · ')), { x: 0.9, y: 6.55, w: 11.5, h: 0.35, fontSize: 12, color: pale });
  }

  /* 2. synthesis */
  {
    const top = [...st.rows].sort((a, b) => b.pannes - a.pannes)[0];
    const title = st.P.length ? plural(st.P.length, 'panne') + ', ' + top.m + ' en tête (' + plural(top.pannes, 'panne') + ')'
      : st.N.length ? 'Aucune panne déclarée, ' + fmtN(st.N.length) + ' NC'
      : 'Aucune panne ni NC déclarée';
    const s = S(title, 'Synthèse');
    const delta = (cur, prev, bad) => {
      const d = Math.round(cur - prev);
      if (!d) return { t: '= ' + per.prevShort, c: MU };
      return { t: (d > 0 ? '▲ +' : '▼ −') + fmtN(Math.abs(d)) + ' vs ' + per.prevShort, c: (d > 0) === bad ? BR : GR };
    };
    const K = [
      ['Pannes', fmtN(st.P.length), delta(st.P.length, pv.P.length, true)],
      ['Taux de défauts', tauxTxt(st.defNb, st.defBob), { t: st.defBob ? fmtN(st.defNb) + ' déf. / ' + fmtN(st.defBob) + ' bob.' + obTxt(OBJR) : 'pas de suivi saisi', c: overO(st.defNb, st.defBob, OBJR) ? BR : MU }, overO(st.defNb, st.defBob, OBJR)],
      ['Suivi des NC', fmtN(st.N.length), { t: plural(st.ncMaj, 'majeur') + ' · ' + plural(st.ncMin, 'mineur'), c: st.ncMaj ? BR : MU }],
      ['Réclamations', fmtN(st.R.length), delta(st.R.length, pv.R.length, true)],
      ['Écarts tournée', fmtN(st.X.length), { t: fmtN(st.ecOuv) + ' encore ouvert' + (st.ecOuv > 1 ? 's' : ''), c: st.ecOuv ? BR : MU }],
      ['Pannes ouvertes', fmtN(bOuv), { t: bRem ? plural(bRem, 'bon reporté', 'bons reportés') : 'bon non soldé', c: bRem ? BR : MU }],
      ['Préventif réalisé', pp.due ? pp.done + '/' + pp.due : '–', { t: pp.due ? pp.rate + ' % du planning' : 'rien de prévu à date', c: pp.due && pp.done < pp.due ? BR : MU }, pp.due && pp.done < pp.due]];
    const gap = 0.13, cw = (12.13 - (K.length - 1) * gap) / K.length;
    K.forEach(([l, v, d, hot], i) => {
      const x = 0.6 + i * (cw + gap), col = hot ? BR : i >= K.length - 2 ? BL : NV;
      card(s, x, 1.45, cw, 1.4, SO, LN);
      s.addShape(p.shapes.RECTANGLE, { x, y: 1.45, w: 0.07, h: 1.4, fill: { color: col }, line: { color: col } });
      tx(s, v, { x: x + 0.15, y: 1.53, w: cw - 0.2, h: 0.58, fontSize: 22, bold: true, color: col, valign: 'middle' });
      tx(s, l, { x: x + 0.15, y: 2.1, w: cw - 0.2, h: 0.3, fontSize: 11.5, color: MU });
      tx(s, d.t, { x: x + 0.15, y: 2.42, w: cw - 0.2, h: 0.36, fontSize: 10, color: d.c });
    });
    /* machines with no entry and no planned stop are listed under the table, not as empty rows */
    const busy = r => r.defBob || r.pannes || r.nc || r.recl || r.essais || r.ecarts || r.prev || pp.of(r.m);
    const quiet = st.rows.filter(r => !busy(r)).map(r => r.m);
    const rows = st.rows.filter(busy).map(r => [{ text: r.m, o: { bold: true } }, r.pannes + (r.pOuv ? ' (' + r.pOuv + ' ouv.)' : ''), r.defBob ? { text: tauxTxt(r.defNb, r.defBob), o: overO(r.defNb, r.defBob, objM(r.m)) ? { color: BR, bold: true } : {} } : '–', r.ncMaj, r.ncMin, fmtN(r.qnc), r.recl, r.essais, r.ecarts + (r.ecOuv ? ' (' + r.ecOuv + ' ouv.)' : ''), pp.of(r.m) || '–']);
    rows.push([{ text: 'Total', o: { bold: true } }, ...[st.P.length + (st.bonOuv ? ' (' + st.bonOuv + ' ouv.)' : ''), tauxTxt(st.defNb, st.defBob), st.ncMaj, st.ncMin, fmtN(st.qnc), st.R.length, st.E.length, st.X.length + (st.ecOuv ? ' (' + st.ecOuv + ' ouv.)' : ''), pp.due ? pp.done + '/' + pp.due : '–'].map(v => ({ text: v, o: { bold: true } }))]);
    const MH = ['Machine / zone', 'Pannes', 'Taux déf.', 'NC maj.', 'NC min.', 'Qté NC (m)', 'Réclam.', 'Essais', 'Écarts', 'Préventif'], MW = [2.5, 1.6, 0.9, 0.75, 0.75, 0.95, 0.8, 0.7, 1.3, 1.25];
    const qt = [st.ncNon ? fmtN(st.ncNon) + ' NC sans gravité (anciennes saisies)' : '', quiet.length ? 'Sans saisie sur la période : ' + (quiet.length > 14 ? quiet.slice(0, 14).join(', ') + ' et ' + (quiet.length - 14) + ' autres' : quiet.join(', ')) : ''].filter(Boolean).join(' · ');
    if (rows.length <= 10) {
      table(s, MH, rows, MW, { y: 3.1, fs: 11, rowH: rows.length > 8 ? 0.3 : 0.34 });
      if (qt) tx(s, trunc(qt, 220), { x: 0.6, y: 3.25 + (rows.length + 1) * (rows.length > 8 ? 0.3 : 0.34), w: 12.13, h: 0.3, fontSize: 10.5, color: MU });
    } else {
      const act = st.rows.filter(busy), top8 = [...act].sort((x, y) => (y.pannes + y.nc + y.ecarts) - (x.pannes + x.nc + x.ecarts)).slice(0, 8).map(r => rows[act.indexOf(r)]);
      tx(s, 'Les 8 machines les plus touchées · tableau complet des ' + plural(act.length, 'machine') + ' page suivante', { x: 0.6, y: 3.0, w: 12.13, h: 0.3, fontSize: 12, color: MU });
      table(s, MH, top8, MW, { y: 3.35, fs: 11, rowH: 0.3 });
      const ls = paged('Tableau par machine', 'Synthèse', MH, rows, MW, 4.95);
      if (qt) tx(ls, trunc(qt, 220), { x: 0.6, y: 6.62, w: 12.13, h: 0.3, fontSize: 10.5, color: MU });
    }
  }

  /* monthly: trend per week */
  if (per.kind === 'mensuel') {
    const W = weeksOf(per).map(w => ({ lab: w.lab, st: stats(c.recs.filter(r => r.date >= w.a && r.date <= w.b), []) }));
    const s = S('Évolution semaine par semaine', 'Synthèse');
    const TY0 = [...TYPES_INT, ''].filter(t => c.recs.some(r => r.type === 'bon' && (r.typeInt || '') === t)), TY = TY0.length ? TY0 : [''];
    chart(s, W.map(w => w.lab), TY.map(t => W.map(w => w.st.P.filter(r => (r.typeInt || '') === t).length)),
      { x: 0.6, y: 1.45, w: 5.95, h: 5.4, dir: 'col', title: "Pannes par type d'intervention (nb)", names: TY.map(t => t || 'Type non renseigné'), colors: [BR, NV, BL, '0F766E', AM, MU].slice(0, TY.length), stack: TY.length > 1 });
    chart(s, W.map(w => w.lab), [W.map(w => w.st.P.length), W.map(w => w.st.N.length), W.map(w => w.st.X.length)],
      { x: 6.78, y: 1.45, w: 5.95, h: 5.4, dir: 'col', title: 'Pannes, NC et écarts par semaine (nb)', names: ['Pannes', 'NC', 'Écarts'], colors: [BR, AM, NV] });
  }

  /* helpers for the charts of the machines */
  const CHART = { showTitle: true, titleFontSize: 14, titleColor: INK, titleFontFace: F, catAxisLabelColor: INK, catAxisLabelFontSize: 10, catAxisLabelFontFace: F, catAxisLineShow: false,
    showLegend: true, legendPos: 'b', legendFontSize: 10.5, legendFontFace: F, legendColor: INK, valGridLine: { style: 'none' }, catGridLine: { style: 'none' } };
  /* Pareto: biggest first, bars + cumulated % (secondary axis) */
  const pareto = (s, items, o) => {
    items = items.filter(x => x[1] > 0).slice(0, 12);
    if (!items.length) return;
    const tot = items.reduce((a, x) => a + x[1], 0); let cum = 0;
    const labels = items.map(x => trunc(x[0], 28)), cv = items.map(x => Math.round((cum += x[1]) / tot * 1000) / 10);
    s.addChart([
      { type: p.charts.BAR, data: [{ name: o.name, labels, values: items.map(x => x[1]) }], options: { barDir: 'col', chartColors: [o.color || BL], barGapWidthPct: items.length <= 3 ? 160 : 60, showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 10.5, dataLabelColor: INK, dataLabelFontFace: F, dataLabelFormatCode: '#,##0;;;' } },
      { type: p.charts.LINE, data: [{ name: '% cumulé', labels, values: cv }], options: { chartColors: [AM], lineSize: 2, lineDataSymbol: 'circle', lineDataSymbolSize: 6, secondaryValAxis: true, secondaryCatAxis: true } }
    ], Object.assign({}, CHART, { x: o.x, y: o.y, w: o.w, h: o.h, title: o.title,
      valAxes: [{ valAxisHidden: true, valGridLine: { style: 'none' } }, { valAxisMinVal: 0, valAxisMaxVal: 100, valAxisLabelFormatCode: '0"%"', valAxisLabelFontSize: 9, valAxisLabelColor: MU, valGridLine: { style: 'none' } }],
      catAxes: [{ catAxisLabelFontSize: items.length > 7 ? 9 : 10, catAxisLabelColor: INK }, { catAxisHidden: true }] }));
  };
  const line = (s, labels, values, o) => s.addChart([
    { type: p.charts.LINE, data: [{ name: o.name, labels, values }], options: { chartColors: [o.color || '7C3AED'], lineSize: 2.5, lineDataSymbol: 'circle', lineDataSymbolSize: 7, showValue: true, dataLabelPosition: 't', dataLabelFontSize: 10, dataLabelColor: INK, dataLabelFontFace: F, dataLabelFormatCode: o.fmt || '0.0' } },
    ...(o.obj ? [{ type: p.charts.LINE, data: [{ name: 'Objectif ' + objTxt(o.obj), labels, values: labels.map(() => o.obj) }], options: { chartColors: [BR], lineSize: 2, lineDash: 'dash', lineDataSymbol: 'none', showValue: false } }] : [])
  ], Object.assign({}, CHART, { x: o.x, y: o.y, w: o.w, h: o.h, title: o.title, valAxisHidden: true, valAxisMinVal: 0, showLegend: !!o.obj }));
  /* periods of the evolution: days of the week, or weeks of the month */
  const buckets = per.kind === 'hebdo' ? Array.from({ length: 7 }, (_, k) => { const d = addD(per.a, k); return { lab: JOURS[k].slice(0, 3) + '. ' + fr(d).slice(0, 5), a: d, b: d }; }) : weeksOf(per);
  /* panne grouped by its nature, or by its type of intervention when the nature is not filled (bons from the system) */
  const panneKey = list => list.some(r => r.nature) ? ['nature', 'Pannes par nature'] : ['typeInt', "Pannes par type d'intervention"];

  /* synthesis: Pareto of the pannes */
  if (st.P.length) {
    const rows = [...st.rows].filter(r => r.pannes).sort((a, b) => b.pannes - a.pannes), top = rows[0], [pk, pt] = panneKey(st.P), by = countBy(st.P, pk);
    const s = S('Pareto des pannes : ' + top.m + ' en tête (' + plural(top.pannes, 'panne') + ' sur ' + st.P.length + ')', 'Synthèse');
    pareto(s, rows.map(r => [r.m, r.pannes]), { x: 0.6, y: 1.45, w: 5.95, h: 5.4, title: 'Pannes par machine (nb, % cumulé)', name: 'Pannes', color: BR });
    pareto(s, by, { x: 6.78, y: 1.45, w: 5.95, h: 5.4, title: pt + ' (nb, % cumulé)', name: 'Pannes', color: NV });
  }

  /* synthesis: rate of défauts = all the défauts / all the bobines; by agent technique, each with his objective */
  if (st.D.length && st.defBob > 0) {
    const zs = [...new Set(c.zones || [])], zl = AGD.length === 1 && AGD[0] ? 'de ' + AGD[0] : zs.length === 1 ? 'de la zone ' + zs[0] : 'de la zone';
    const hot = overO(st.defNb, st.defBob, OBJR);
    const s = S((AGD.length > 1 ? 'Taux de défauts par agent technique · zone ' : 'Taux de défauts ' + zl + ' : ') + tauxTxt(st.defNb, st.defBob) + (OBJR ? ' (objectif ' + objTxt(OBJR) + ')' : ' (' + plural(st.defNb, 'défaut') + ' sur ' + plural(st.defBob, 'bobine') + ')'), 'Synthèse');
    [['Total des défauts', fmtN(st.defNb), NV], ['Total des bobines', fmtN(st.defBob), NV], ['Taux de défauts ' + zl, tauxTxt(st.defNb, st.defBob), hot ? BR : OBJR ? GR : '7C3AED']].forEach(([l, v, col], i) => {
      const x = 0.6 + i * 1.98;
      card(s, x, 1.45, 1.85, 1.25, SO, LN);
      s.addShape(p.shapes.RECTANGLE, { x, y: 1.45, w: 0.07, h: 1.25, fill: { color: col }, line: { color: col } });
      tx(s, v, { x: x + 0.15, y: 1.5, w: 1.65, h: 0.55, fontSize: 22, bold: true, color: col, valign: 'middle' });
      tx(s, l, { x: x + 0.15, y: 2.05, w: 1.65, h: 0.55, fontSize: 10.5, color: MU });
    });
    if (OBJR) tx(s, 'Objectif ' + (AGD.length === 1 && AGD[0] ? 'de ' + AGD[0] : 'de la zone') + ' : ' + objTxt(OBJR) + (hot ? ' · dépassé' : ' · respecté'), { x: 0.6, y: 2.78, w: 5.8, h: 0.3, fontSize: 12, bold: true, color: hot ? BR : GR });
    const y0 = OBJR ? 3.15 : 2.9;
    if (AGD.length > 1) {
      /* one line per agent technique: his machines, his rate, his objective */
      const A = AGD.map(a => { const rs = st.rows.filter(r => r.defBob > 0 && agentOfM(r.m) === a), d = rs.reduce((x, r) => x + r.defNb, 0), b = rs.reduce((x, r) => x + r.defBob, 0); return { a: a || 'Sans agent', d, b, o: objAg(a), n: rs.length }; })
        .sort((x, y) => tauxOf(y.d, y.b) - tauxOf(x.d, x.b));
      table(s, ['Agent technique', 'Machines', 'Bobines', 'Défauts', 'Taux', 'Objectif'], A.map(x => [{ text: x.a, o: { bold: true } }, x.n, fmtN(x.b), fmtN(x.d), { text: tauxTxt(x.d, x.b), o: overO(x.d, x.b, x.o) ? { color: BR, bold: true } : { color: x.o ? GR : INK, bold: true } }, x.o ? objTxt(x.o) : '–'])
        .concat([[{ text: 'Total zone', o: { bold: true } }, '', { text: fmtN(st.defBob), o: { bold: true } }, { text: fmtN(st.defNb), o: { bold: true } }, { text: tauxTxt(st.defNb, st.defBob), o: { bold: true, color: hot ? BR : INK } }, OBJ ? objTxt(OBJ) : '–']]),
        [1.9, 0.9, 1.0, 0.9, 0.9, 0.9], { x: 0.6, y: y0, w: 5.8, fs: 10.5, rowH: 0.32 });
      chart(s, A.map(x => x.a), [A.map(x => tauxOf(x.d, x.b) || 0), A.map(x => x.o || 0)], { x: 6.78, y: 1.45, w: 5.95, h: 5.4, dir: 'col', title: 'Taux de défauts par agent technique (%)', names: ['Taux', 'Objectif'], colors: ['7C3AED', BR], extra: { dataLabelFormatCode: '0.0;;;' } });
    } else {
      const rows = st.rows.filter(r => r.defBob > 0).sort((a, b) => tauxOf(b.defNb, b.defBob) - tauxOf(a.defNb, a.defBob));
      const T_ = rows.map(r => [{ text: r.m, o: { bold: true } }, fmtN(r.defBob), fmtN(r.defNb), { text: tauxTxt(r.defNb, r.defBob), o: overO(r.defNb, r.defBob, objM(r.m)) ? { color: BR, bold: true } : { bold: true } }])
        .concat([[{ text: 'Total', o: { bold: true } }, { text: fmtN(st.defBob), o: { bold: true } }, { text: fmtN(st.defNb), o: { bold: true } }, { text: tauxTxt(st.defNb, st.defBob), o: { bold: true, color: hot ? BR : INK } }]]);
      table(s, ['Machine', 'Bobines', 'Défauts', 'Taux'], T_.slice(0, 13), [2.2, 1.2, 1.2, 1.2], { x: 0.6, y: y0, w: 5.8, fs: T_.length > 10 ? 9.5 : 10.5, rowH: T_.length > 10 ? 0.26 : 0.3 });
      if (T_.length > 13) tx(s, '… et ' + (T_.length - 13) + ' autres machines (voir chaque machine)', { x: 0.6, y: 6.75, w: 5.8, h: 0.28, fontSize: 10, color: MU });
      const days = [...new Set(st.D.map(r => r.date))].sort(), dv = days.map(d => { const a = st.D.filter(r => r.date === d); return tauxOf(sum(a, 'nbDefauts'), sum(a, 'nbBobines')) || 0; });
      line(s, days.map(d => fr(d).slice(0, 5)), dv, { x: 6.78, y: 1.45, w: 5.95, h: 5.4, title: 'Taux de défauts ' + zl + ' par jour (%)', name: 'Taux (%)', obj: OBJR });
    }
  }

  /* preventive stops */
  if (pp.list.length || pp.extra.length) {
    const col = e => /^Réalisé/.test(e) ? { color: GR, bold: true } : e === 'À venir' ? { color: MU } : /instruction temp/.test(e) ? { color: AMT, bold: true } : { color: BR, bold: true };
    const arr = r => r ? (r.arret || (r.realise ? 'Oui' : '')) : '';
    const work = r => trunc(r && (r.description || r.instructionTxt || r.raison), 95);
    const rows = [...pp.list.map(o => [JOURS[(pd(o.date).getDay() + 6) % 7].slice(0, 3) + '. ' + fr(o.date), o.m, arr(o.rec), { text: o.etat, o: col(o.etat) }, o.rec ? fr(o.rec.date) : '', o.rec && o.rec.duree ? fmtN(num(o.rec.duree)) : '', work(o.rec), trunc(o.rec && o.rec.anomalies, 80), (o.rec && o.rec.bt) || '']),
      ...pp.extra.sort(byDate).map(r => ['Hors planning', r.machine, arr(r), { text: prevEtat(r), o: col(prevEtat(r)) }, fr(r.date), r.duree ? fmtN(num(r.duree)) : '', work(r), trunc(r.anomalies, 80), r.bt || ''])];
    paged(pp.due ? 'Préventif : ' + pp.done + ' réalisé' + (pp.done > 1 ? 's' : '') + ' sur ' + pp.due + ' prévu' + (pp.due > 1 ? 's' : '') + ' (' + pp.rate + ' %)' + (pp.nonArr ? ', ' + pp.nonArr + ' machine' + (pp.nonArr > 1 ? 's' : '') + ' non arrêtée' + (pp.nonArr > 1 ? 's' : '') : '') : 'Arrêts préventifs planifiés', 'Préventif',
      ['Jour prévu', 'Machine', 'Arrêtée', 'Résultat', 'Saisi le', 'Durée (min)', 'Travaux / instruction temporaire', 'Anomalies constatées', 'N° OT'], rows,
      [1.3, 1.4, 0.85, 1.6, 0.95, 0.75, 2.6, 1.95, 0.93]);
  }

  /* one part per machine: summary, evolution, Pareto, then its pannes, défauts, NC and other entries */
  const busyM = r => r.defBob || r.pannes || r.nc || r.recl || r.essais || r.ecarts || r.prev || BN.some(b => b.machine === r.m) || c.all.some(x => x.machine === r.m && isOpen(x) && x.date <= per.b);
  st.rows.filter(busyM).forEach(R => {
    const m = R.m, sec = m, of = t => c.recs.filter(r => r.type === t && r.machine === m);
    const P = of('bon'), D = of('defm'), N = of('nc'), RE = of('recl'), E = of('essai'), X = of('ecart'), B = BN.filter(r => r.machine === m);
    const ppm = pp.list.filter(o => o.m === m), due = ppm.filter(o => o.due).length, done = ppm.filter(o => o.done).length;
    const bo = B.filter(isOpen).length, maj = N.filter(r => r.gravite === 'Majeur').length, mnr = N.filter(r => r.gravite === 'Mineur').length;
    const xo = X.filter(isOpen).length;
    const tp = [P.length ? plural(P.length, 'panne') : '', R.defBob ? 'taux de défauts ' + tauxTxt(R.defNb, R.defBob) : '', N.length ? fmtN(N.length) + ' NC' : '', X.length ? plural(X.length, 'écart') : '', RE.length ? plural(RE.length, 'réclamation') : ''].filter(Boolean);
    const title = m + ' : ' + (tp.length ? tp.slice(0, 3).join(', ') : bo ? plural(bo, 'bon encore ouvert', 'bons encore ouverts') : 'rien de nouveau sur la période');
    const s = S(title, sec, 'Machine ' + m + '  ·  ' + per.label + ' · ' + per.range);
    /* cards */
    const K = [['Pannes', fmtN(P.length), { t: bo ? plural(bo, 'bon ouvert', 'bons ouverts') : 'aucun bon ouvert', c: bo ? BR : MU }, false],
      ['Taux de défauts', tauxTxt(R.defNb, R.defBob), { t: R.defBob ? fmtN(R.defNb) + ' déf. / ' + fmtN(R.defBob) + ' bob.' + obTxt(objM(m)) : 'pas de suivi saisi', c: overO(R.defNb, R.defBob, objM(m)) ? BR : MU }, overO(R.defNb, R.defBob, objM(m))],
      ['NC', fmtN(N.length), { t: plural(maj, 'majeur') + ' · ' + plural(mnr, 'mineur'), c: maj ? BR : MU }, maj > 0],
      ['Réclamations', fmtN(RE.length), { t: E.length ? plural(E.length, 'essai') : '', c: MU }, false],
      ['Écarts tournée', fmtN(X.length), { t: xo ? xo + ' encore ouvert' + (xo > 1 ? 's' : '') : '', c: xo ? BR : MU }, false],
      ['Préventif', due ? done + '/' + due : '–', { t: due ? Math.round(100 * done / due) + ' % du planning' : 'rien de prévu à date', c: due && done < due ? BR : MU }, due && done < due]];
    const gap = 0.13, cw = (12.13 - (K.length - 1) * gap) / K.length;
    K.forEach(([l, v, d, hot], i) => {
      const x = 0.6 + i * (cw + gap), col = hot ? BR : NV;
      card(s, x, 1.4, cw, 1.15, SO, LN);
      s.addShape(p.shapes.RECTANGLE, { x, y: 1.4, w: 0.07, h: 1.15, fill: { color: col }, line: { color: col } });
      tx(s, v, { x: x + 0.15, y: 1.45, w: cw - 0.2, h: 0.5, fontSize: 20, bold: true, color: col, valign: 'middle' });
      tx(s, l, { x: x + 0.15, y: 1.95, w: cw - 0.2, h: 0.26, fontSize: 11, color: MU });
      tx(s, d.t, { x: x + 0.15, y: 2.21, w: cw - 0.2, h: 0.28, fontSize: 9.5, color: d.c });
    });
    /* evolution and Pareto of the pannes */
    const inB = (a, w) => a.filter(r => r.date >= w.a && r.date <= w.b).length;
    chart(s, buckets.map(w => w.lab), [buckets.map(w => inB(P, w)), buckets.map(w => inB(N, w)), buckets.map(w => inB(X, w))],
      { x: 0.6, y: 2.75, w: 5.95, h: 4.2, dir: 'col', title: 'Évolution ' + (per.kind === 'hebdo' ? 'jour par jour' : 'semaine par semaine') + ' (nb)', names: ['Pannes', 'NC', 'Écarts'], colors: [BR, AM, NV] });
    if (P.length) { const [pk, pt] = panneKey(P); pareto(s, countBy(P, pk), { x: 6.78, y: 2.75, w: 5.95, h: 4.2, title: 'Pareto : ' + pt.toLowerCase(), name: 'Pannes', color: BR }); }
    else tx(s, 'Aucune panne déclarée sur la période.', { x: 6.78, y: 4.5, w: 5.95, h: 0.5, fontSize: 14, color: GR, bold: true, align: 'center' });
    /* défauts and NC: curve of the rate, Pareto of the types */
    const L = D.flatMap(x => defLines(x.details)), dd = [...new Set(D.map(r => r.date))].sort();
    if (D.length || N.length) {
      const s2 = S(m + ' : défauts et NC', sec, 'Machine ' + m + '  ·  ' + per.label + ' · ' + per.range);
      const dv = dd.map(d => { const a = D.filter(r => r.date === d); return tauxOf(sum(a, 'nbDefauts'), sum(a, 'nbBobines')); });
      if (dd.length && R.defBob) line(s2, dd.map(d => fr(d).slice(0, 5)), dv.map(v => v || 0), { x: 0.6, y: 1.45, w: 5.95, h: 5.4, title: 'Courbe du taux de défauts par jour (%) · moyenne ' + tauxTxt(R.defNb, R.defBob), name: 'Taux (%)', obj: objM(m) });
      else if (N.length) chart(s2, buckets.map(w => w.lab), [buckets.map(w => N.filter(r => r.gravite === 'Majeur' && r.date >= w.a && r.date <= w.b).length), buckets.map(w => N.filter(r => r.gravite !== 'Majeur' && r.date >= w.a && r.date <= w.b).length)],
        { x: 0.6, y: 1.45, w: 5.95, h: 5.4, dir: 'col', stack: true, title: 'Évolution des NC (nb)', names: ['Majeures', 'Mineures'], colors: [BR, AM] });
      const types = L.length ? countBy(L, 't') : N.length ? countBy(N, 'defaut') : [];
      if (types.length) pareto(s2, types, { x: 6.78, y: 1.45, w: 5.95, h: 5.4, title: 'Pareto : ' + (L.length ? 'défauts par type' : 'NC par type de défaut'), name: L.length ? 'Défauts' : 'NC', color: '7C3AED' });
      else tx(s2, D.length ? 'Pas de détail des défauts par type.' : '', { x: 6.78, y: 4.0, w: 5.95, h: 0.5, fontSize: 13, color: MU, align: 'center' });
    }
    /* its pannes (bons) */
    if (B.length) {
      const sol = B.filter(r => r.etatBon === 'Soldé').length, ref = per.b < today() ? per.b : today(), late = r => isOpen(r) && !!r.prevu && r.prevu < ref;
      paged(m + ' : ' + plural(B.length, 'bon') + ', ' + plural(sol, 'soldé') + ', ' + fmtN(bo) + ' encore ouvert' + (bo > 1 ? 's' : ''), sec,
        ['N° BT', 'Créé le', 'Soldé le', 'Type', 'Nature / description', 'Reports', 'Prévu le', 'Intervenant', 'État', 'Action réalisée'],
        [...B].sort((a, b) => (isOpen(b) - isOpen(a)) || byDate(a, b)).map(r => [r.bt || '', fr(r.date), r.etatBon === 'Soldé' ? fr(r.dateSolde) : '', r.typeInt || '', trunc([r.nature, r.description].filter(Boolean).join(' – '), 110), nReem(r) ? nReem(r) + ' fois' : '',
          { text: fr(r.prevu), o: late(r) ? { color: BR, bold: true } : {} }, trunc(r.intervenant, 40), { text: r.etatBon || 'En cours', o: isOpen(r) ? { color: BR, bold: true } : { color: GR } }, trunc(r.action, 70)]),
        [0.9, 0.95, 0.95, 0.95, 2.9, 0.7, 0.95, 1.3, 0.85, 1.68]);
    }
    /* its défauts, day by day, and the detail by bobine */
    if (D.length) {
      paged(m + ' : défauts par jour (' + plural(R.defNb, 'défaut') + ' sur ' + plural(R.defBob, 'bobine') + ')', sec, ['Date', 'Total bobines', 'Total défauts', 'Taux de défauts', 'Types de défauts / observations'],
        dd.map(d => { const a = D.filter(r => r.date === d), nb = sum(a, 'nbDefauts'), bb = sum(a, 'nbBobines'); return [fr(d), fmtN(bb), fmtN(nb), { text: tauxTxt(nb, bb), o: overO(nb, bb, objM(m)) ? { bold: true, color: BR } : { bold: true } }, trunc([defTypes(a.flatMap(x => defLines(x.details))), ...a.map(x => x.observations)].filter(Boolean).join(' · '), 180)]; })
          .concat([[{ text: 'Total', o: { bold: true } }, { text: fmtN(R.defBob), o: { bold: true } }, { text: fmtN(R.defNb), o: { bold: true } }, { text: tauxTxt(R.defNb, R.defBob), o: overO(R.defNb, R.defBob, objM(m)) ? { bold: true, color: BR } : { bold: true } }, objM(m) ? 'Objectif : ' + objTxt(objM(m)) + (agentOfM(m) ? ' (' + agentOfM(m) + ')' : '') : '']]),
        [1.3, 1.5, 1.5, 1.5, 6.33]);
      const DL = D.flatMap(x => defLines(x.details).filter(l => l.a || l.b || l.m || l.o).map(l => [x.date, l.a, l.b, l.t, l.m, l.o])).sort((a, b) => a[0].localeCompare(b[0]) || a[2].localeCompare(b[2], 'fr', { numeric: true })).map(l => [fr(l[0]), ...l.slice(1)]);
      if (DL.length) paged(m + ' : détail des défauts (' + plural(DL.length, 'défaut') + ' sur ' + plural(new Set(DL.map(l => l[2])).size, 'bobine') + ')', sec,
        ['Date', 'Article', 'N° bobine', 'Type de défaut', 'Métrage (m)', 'Opérateur'], DL, [1.1, 2.5, 1.6, 3.0, 1.3, 2.63]);
    }
    /* its NC */
    if (N.length) paged(m + ' : détail des NC (' + [maj ? plural(maj, 'majeure') : '', mnr ? plural(mnr, 'mineure') : '', N.length - maj - mnr ? fmtN(N.length - maj - mnr) + ' sans gravité' : ''].filter(Boolean).join(', ') + ')', sec, ['Date', 'OF / article', 'Défaut', 'Gravité', 'Description', 'Qté (m)', 'Décision', 'Action', 'Statut'],
      [...N].sort((a, b) => (b.gravite === 'Majeur') - (a.gravite === 'Majeur') || byDate(a, b)).map(r => [fr(r.date), trunc([r.of, r.article].filter(Boolean).join(' / '), 36), r.defaut || '', { text: r.gravite || '–', o: r.gravite === 'Majeur' ? { color: BR, bold: true } : {} }, trunc(r.description, 90), r.quantite ? fmtN(num(r.quantite)) : '', r.decision || '', trunc(r.action, 70), st_(r)]),
      [0.95, 1.5, 1.5, 0.85, 2.4, 0.75, 1.3, 1.95, 0.93]);
    /* its réclamations, essais and écarts */
    /* its plan of actions: what is still open at the end of the period */
    const refA = per.b < today() ? per.b : today(), OA2 = c.all.filter(r => r.machine === m && isOpen(r) && r.date <= per.b).sort(byDate), lateA = OA2.filter(r => dueOf(r) && dueOf(r) < refA).length;
    const O = [...RE, ...E, ...X].sort(byDate);
    if (O.length) paged(m + ' : réclamations, essais et écarts', sec, ['Date', 'Type', 'Sujet', 'Gravité / résultat / catégorie', 'Action', 'Responsable', 'Statut'],
      O.map(r => [fr(r.date), T[r.type].label, trunc(subj(r), 120), r.type === 'recl' ? r.gravite || '' : r.type === 'essai' ? r.resultat || '' : r.categorie || '', trunc(r.action || r.actionImm || r.observations, 80), trunc(r[T[r.type].resp], 30), st_(r)]),
      [0.95, 1.2, 3.6, 1.6, 2.4, 1.25, 1.13]);
    if (OA2.length) paged(m + " : plan d'actions (" + plural(OA2.length, 'action ouverte', 'actions ouvertes') + (lateA ? ', dont ' + lateA + ' en retard' : '') + ')', sec, ['Ouvert le', 'Type', 'Sujet', 'Responsable', 'Échéance', 'Statut', 'Âge (j)'],
      OA2.map(r => [fr(r.date), T[r.type].label, trunc(subj(r), 140), trunc(r[T[r.type].resp], 40), { text: fr(dueOf(r)), o: dueOf(r) && dueOf(r) < refA ? { color: BR, bold: true } : {} }, { text: etatOf(r) || 'Ouvert', o: { color: r.statut === 'En cours' ? AMT : BR, bold: true } }, Math.max(0, daysBetween(r.date, refA))]),
      [0.95, 1.2, 4.9, 1.6, 1.05, 1.43, 1.0]);
  });

  return p;
}

/* rewrite a zip without folder entries: some cloud drives refuse office files that have them */
async function zipNoDirs(JSZip, data, type) {
  const src = await JSZip.loadAsync(data), out = new JSZip();
  for (const f of Object.values(src.files)) if (!f.dir) out.file(f.name, await f.async('uint8array'), { createFolders: false });
  return out.generateAsync({ type, compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
}

/* ===== Excel (SheetJS) ===== */
function buildXlsx(XLSX, recs, machines, objOf) {
  const objF = typeof objOf === 'function' ? objOf : () => cleanObj(objOf);
  const wb = XLSX.utils.book_new(), st = stats(recs, machines);
  const syn = [['Machine / zone', 'Pannes', 'Pannes ouvertes', 'Total bobines', 'Total défauts', 'Taux de défauts (%)', 'Objectif taux (%)', 'NC', 'NC majeurs', 'NC mineurs', 'Qté NC (m)', 'Déchet (kg)', 'Réclamations', 'Essais', 'Écarts', 'Écarts ouverts', 'Arrêts préventifs', 'Préventif (min)'],
    ...st.rows.map(r => [r.m, r.pannes, r.pOuv, r.defBob || '', r.defBob ? r.defNb : '', r.defBob ? tauxOf(r.defNb, r.defBob) : '', objF(r.m) || '', r.nc, r.ncMaj, r.ncMin, r.qnc, sum(st.N.filter(x => x.machine === r.m), 'dechet'), r.recl, r.essais, r.ecarts, r.ecOuv, r.prev, r.prevMin])];
  const ws0 = XLSX.utils.aoa_to_sheet(syn); ws0['!cols'] = syn[0].map((_, i) => ({ wch: i ? 13 : 22 }));
  XLSX.utils.book_append_sheet(wb, ws0, 'Synthèse');
  TORDER.forEach(t => {
    const fs = allFields(t), rows = recs.filter(r => r.type === t).sort(byDate);
    const aoa = [fs.map(f => f.l), ...rows.map(r => fs.map(f => {
      const v = r[f.k];
      if (v === undefined || v === null || v === '') return '';
      return f.t === 'num' ? num(v) : f.t === 'date' ? fr(v) : f.t === 'photo' ? 'Oui' : f.t === 'defl' ? defTypes(defLines(v)) : String(v);
    }))];
    if (t === 'bon') { aoa[0].push('Nombre de reports'); rows.forEach((r, i) => aoa[i + 1].push(nReem(r))); }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = aoa[0].map((_, i) => { const f = fs[i]; return { wch: !f ? 12 : f.t === 'area' ? 42 : f.k === 'machine' ? 20 : 14 }; });
    XLSX.utils.book_append_sheet(wb, ws, T[t].plural.slice(0, 31));
  });
  const DL = recs.filter(r => r.type === 'defm').sort(byDate).flatMap(r => defLines(r.details).map(l => [fr(r.date), r.poste || '', r.machine, l.a, l.b, l.t, l.m === '' ? '' : num(l.m), l.o]));
  if (DL.length) { const ws = XLSX.utils.aoa_to_sheet([['Date', 'Poste', 'Machine', 'Article', 'N° bobine', 'Type de défaut', 'Métrage (m)', 'Opérateur'], ...DL]); ws['!cols'] = [12, 10, 20, 22, 14, 26, 12, 20].map(wch => ({ wch })); XLSX.utils.book_append_sheet(wb, ws, 'Détail des défauts'); }
  return XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
}

/* ===== sample data for testing reports (never saved) ===== */
function sampleRecords(endDate, machines, plan) {
  let seed = 7; const rnd = () => (seed = (seed * 9301 + 49297) % 233280) / 233280;
  const pick = a => a[Math.floor(rnd() * a.length)];
  const ms = machines.length ? machines : DEF_MACHINES, lines = ms.filter(m => !/^ZONE/i.test(m)), out = [];
  const mk = (type, date, o) => out.push(Object.assign({ id: 'ex' + out.length, type, date, poste: pick(POSTES), machine: pick(type === 'ecart' ? ms : lines), statut: rnd() < 0.7 ? 'Clôturé' : pick(['Ouvert', 'En cours']), sample: true }, o));
  const txt = {
    panne: [['Rupture courroie cabestan', 'Remplacement courroie'], ['Défaut variateur enrouleur', 'Reset + contrôle câblage'], ['Fuite huile réducteur', 'Changement joint'], ['Capteur diamètre hors service', 'Nettoyage + recalibrage'], ['Chauffe zone 3 en défaut', 'Remplacement collier chauffant']],
    nc: [['Claquage au spark test', 'Recoupe zone défaut'], ['Diamètre hors tolérance au démarrage', 'Réglage filière'], ['Excentricité isolant', 'Centrage tête'], ['Grains en surface', 'Changement filtre']],
    ecart: ['Opérateur sans lunettes de protection', 'Fiche autocontrôle non remplie', 'Vitesse ligne différente de la gamme', 'Fût de silane non fermé', 'Zone encombrée autour du dérouleur', 'Température zone 2 hors consigne']
  };
  for (let i = 0; i < 75; i++) {
    const date = addD(endDate, -Math.floor(rnd() * 40)), x = rnd();
    if (x < 0.32) {
      const [d, a] = pick(txt.panne), deb = 6 + Math.floor(rnd() * 14), ok = rnd() < 0.75;
      mk('bon', date, { nature: pick(NATURES.slice(0, 7)), priorite: pick(['Urgente', 'Normale']), description: d, action: ok ? a : '', intervenant: pick(['Équipe méca', 'Équipe élec']), bt: 'BT-' + (4100 + i), etatBon: ok ? 'Soldé' : 'En cours', typeInt: 'Curative', prevu: date, dateSolde: ok ? date : '' });
      normalize(out[out.length - 1]);
    }
    else if (x < 0.55) { const [d, a] = pick(txt.nc); mk('nc', date, { of: 'OF' + (25000 + i), article: pick(['U-1000 R2V 3x2,5', 'H07V-U 1,5', 'XLPE 1x240']), defaut: pick(T.nc.f.find(f => f.k === 'defaut').o.slice(0, 7)), gravite: rnd() < 0.3 ? 'Majeur' : 'Mineur', description: d, quantite: 20 + Math.floor(rnd() * 300), dechet: Math.floor(rnd() * 40), decision: pick(T.nc.f.find(f => f.k === 'decision').o), action: a }); }
    else if (x < 0.62) mk('recl', date, { origine: pick(T.recl.f.find(f => f.k === 'origine').o), client: pick(['Client A', 'Poste câblage', 'Labo qualité']), ref: 'REC-' + (300 + i), description: pick(['Diamètre extérieur hors spécification', 'Marquage illisible', 'Longueur touret inférieure']), gravite: pick(T.recl.f.find(f => f.k === 'gravite').o), action: 'Analyse 5 pourquoi en cours', responsable: 'Agent technique', echeance: addD(date, 10) });
    else if (x < 0.69) mk('essai', date, { ref: 'DE-' + (80 + i), demandeur: pick(['Méthodes', 'Qualité', 'Production']), objet: pick(T.essai.f.find(f => f.k === 'objet').o), article: pick(['XLPE 1x150', 'PVC 3G2,5']), description: pick(['Nouvelle filière 4,2 mm', 'Matière fournisseur B', 'Vitesse +10 %']), resultat: pick(T.essai.f.find(f => f.k === 'resultat').o) });
    else mk('ecart', date, { heure: pad(7 + Math.floor(rnd() * 12)) + ':30', categorie: pick(T.ecart.f.find(f => f.k === 'categorie').o.slice(0, 9)), description: pick(txt.ecart), actionImm: 'Rappel à l’opérateur', responsable: 'Chef de ligne', echeance: addD(date, 3) });
  }
  for (let x = addD(endDate, -40); x <= endDate; x = addD(x, 1)) {
    const wd = (pd(x).getDay() + 6) % 7 + 1;
    normPlan(plan).filter(p => p.d === wd).flatMap(p => p.one ? [{ m: p.ms[(wd + isoWeek(x).w) % p.ms.length] }] : p.ms.map(m => ({ m }))).forEach(p => {
      const y = rnd(); if (y > 0.93) return;
      const ok = y < 0.8, deb = 6 + Math.floor(rnd() * 3), ins = rnd() < 0.6;
      mk('prev', x, ok ? { machine: p.m, arret: 'Oui', realise: 'Réalisé', debut: pad(deb) + ':00', fin: pad(deb + 3) + ':00', duree: 180, description: pick(['Graissage + contrôle courroies', 'Nettoyage tête et filières', 'Contrôle serrage électrique', 'Vidange réducteur']), anomalies: rnd() < 0.3 ? 'Roulement bruyant à remplacer' : '', intervenant: 'Maintenance', bt: 'OT-' + (700 + out.length), statut: 'Clôturé' }
        : { machine: p.m, arret: 'Non', instruction: ins ? 'Oui' : 'Non', instructionTxt: ins ? 'Graissage manuel + surveillance température palier chaque 2 h' : '', raison: 'Commande urgente en cours', intervenant: 'Maintenance', bt: 'OT-' + (700 + out.length), statut: 'Ouvert' });
    });
  }
  const travaux = ['Changer roulement cabestan', 'Reprendre fuite air dérouleur', 'Remplacer thermocouple zone 2', 'Contrôler capteur de diamètre', 'Changer courroie enrouleur', 'Réparer protection carter'];
  for (let i = 0; i < 14; i++) {
    const date = addD(endDate, -Math.floor(rnd() * 30)), y = rnd(), re = rnd() < 0.35, prevu = re ? addD(date, 1 + Math.floor(rnd() * 3)) : date;
    const etat = y < 0.55 ? 'Soldé' : re ? 'Reporté' : 'En cours';
    const r = { machine: pick(lines), bt: 'BT-' + (5200 + i), typeInt: y < 0.6 ? 'Curative' : pick(TYPES_INT), nature: pick(NATURES.slice(0, 5)), priorite: pick(T.bon.f.find(f => f.k === 'priorite').o), description: pick(travaux), etatBon: etat, prevu: prevu > endDate ? endDate : prevu,
      reemis: re ? fr(date) + ' : non réalisé (machine non disponible) – reporté au ' + fr(prevu) : '', intervenant: pick(['Équipe méca', 'Équipe élec']) };
    if (etat === 'Soldé') { r.dateSolde = r.prevu; r.action = 'Travaux réalisés, machine testée'; }
    mk('bon', date, r); normalize(out[out.length - 1]);
  }
  /* défauts : chaque jour ouvré, bobines et défauts de quelques machines */
  for (let x = addD(endDate, -40); x <= endDate; x = addD(x, 1)) {
    if (pd(x).getDay() === 0) continue;
    lines.slice(0, 3).forEach(m => { const b = 80 + Math.floor(rnd() * 180), d = Math.floor(rnd() * 10);
      const art = pick(['U-1000 R2V 3x2,5', 'H07V-U 1,5', 'XLPE 1x240']), op = pick(['Opérateur A', 'Opérateur B', 'Opérateur C']), bob = [];
      const L = Array.from({ length: d }, () => { if (!bob.length || rnd() < 0.6) bob.push('B' + (2000 + Math.floor(rnd() * 900))); return { a: art, b: pick(bob), t: pick(T.nc.f.find(f => f.k === 'defaut').o.slice(0, 7)), m: String(10 + Math.floor(rnd() * 900)), o: op }; });
      mk('defm', x, { machine: m, nbBobines: String(b), nbDefauts: String(d), details: L.length ? JSON.stringify(L) : '' }); normalize(out[out.length - 1]); });
  }
  return out;
}

/* ---------- import of the Excel files of the company system ----------
   Read with a small reader of our own (the zip comes from JSZip): only values, no formula or macro is run. */
const xmlText = s => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16))).replace(/&amp;/g, '&');
const colIdx = ref => { let n = 0; for (const ch of ref || '') n = n * 26 + ch.charCodeAt(0) - 64; return ref ? n - 1 : -1; };
const tText = x => xmlText([...String(x).replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => m[1]).join(''));
async function readXlsx(JSZip, data) {
  const z = await JSZip.loadAsync(data), file = p => z.file(p) ? z.file(p).async('string') : Promise.resolve('');
  const ss = [...(await file('xl/sharedStrings.xml')).matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => tText(m[1]));
  const wb = await file('xl/workbook.xml'), rels = await file('xl/_rels/workbook.xml.rels');
  const target = rid => { const m = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(x => x[0]).find(x => x.includes('Id="' + rid + '"')), t = m && /\bTarget="([^"]*)"/.exec(m); return t ? (t[1].startsWith('/') ? t[1].slice(1) : 'xl/' + t[1].replace(/^\.\//, '')) : ''; };
  const out = [];
  for (const sm of [...wb.matchAll(/<sheet\b[^>]*>/g)].slice(0, 30)) {
    const x = await file(target((/\br:id="([^"]*)"/.exec(sm[0]) || [])[1])); if (!x) continue;
    const rows = [];
    for (const rm of x.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const rn = +((/\br="(\d+)"/.exec(rm[1]) || [])[1] || rows.length + 1) - 1, row = [];
      if (!(rn >= 0 && rn < 100000)) continue;
      for (const cm of (rm[2] || '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const a = cm[1], body = cm[2] || '', ci = colIdx((/\br="([A-Z]{1,3})\d*"/.exec(a) || [])[1]), t = (/\bt="([^"]*)"/.exec(a) || [])[1] || 'n', v = (/<v>([\s\S]*?)<\/v>/.exec(body) || [])[1];
        const val = t === 's' ? (v === undefined ? null : ss[+v] ?? '') : t === 'inlineStr' ? tText(body) : t === 'str' || t === 'e' ? (v === undefined ? null : xmlText(v)) : t === 'b' ? v === '1' : v === undefined || v === '' ? null : +v;
        row[ci >= 0 && ci < 1000 ? ci : row.length] = val;
      }
      rows[rn] = row;
    }
    out.push({ name: xmlText((/\bname="([^"]*)"/.exec(sm[0]) || [])[1] || ''), rows: Array.from(rows, r => r || []) });
  }
  return out;
}
const normH = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
/* Excel date (serial number, or text dd/mm/yyyy) -> yyyy-mm-dd */
const xlDate = v => {
  if (typeof v === 'number' && v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10);
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(v ?? '').trim()) || /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v ?? '').trim());
  return !m ? '' : m[1].length === 4 ? m[1] + '-' + m[2] + '-' + m[3] : m[3] + '-' + pad(+m[2]) + '-' + pad(+m[1]);
};
/* machine names of the system file -> names of the machine base (spaces and case ignored) */
const machKey = s => String(s ?? '').toUpperCase().replace(/\s+/g, '');
const machineMatcher = names => { const m = new Map(names.map(n => [machKey(n), n])); Object.entries(ALIAS).forEach(([a, b]) => { if (m.has(machKey(b))) m.set(machKey(a), m.get(machKey(b))); }); return s => m.get(machKey(s)) || ''; };
/* type of intervention codes of the system */
const TYPE_SYS = { CURATIF: 'Curative', AMELIOR: 'Amélioration', ADAP_TR: 'Adap TR', ADAP_TR_NF: 'Adap TR', PREV_PLAN: 'Prév plan', PREV_PLA: 'Prév plan', PREV_N_PLA: 'Prév non plan', PREV_N_PLAN: 'Prév non plan', CONSO: 'Conso', COURBE: 'Courbe' };
const idPart = s => machKey(s).replace(/[^A-Z0-9]/g, '_').slice(0, 30);
const cap = s => String(s).toLowerCase().replace(/(^|[\s/-])\S/g, x => x.toUpperCase());
/* « Intervention - intervenant »: one line per intervenant, so the lines of one Numéro make one panne (bon) */
function sysInterventions(rows) {
  const hi = rows.findIndex(r => r.some(c => normH(c) === 'numero') && r.some(c => normH(c) === 'machine'));
  if (hi < 0) return null;
  const H = rows[hi].map(normH), col = (...k) => H.findIndex(h => k.includes(h));
  const C = { num: col('numero'), date: col('date demande'), mach: col('machine'), type: col('type int', 'type intervention'), rec: col('date reception'), panne: col('panne'), trav: col('travaux'), agent: col('nom agent maint', 'nom agent maintenance'), etat: col('etat') };
  if (C.date < 0 || C.mach < 0) return null;
  const by = new Map(), get = (r, i) => i < 0 ? '' : String(r[i] ?? '').replace(/\s+/g, ' ').trim();
  for (const r of rows.slice(hi + 1)) {
    const n = get(r, C.num); if (!/^\d{1,12}$/.test(n)) continue;
    const g = by.get(n) || { n, date: '', mach: '', type: '', rec: '', panne: '', trav: [], agents: [], etats: [] };
    const d = xlDate(r[C.date]), rc = C.rec < 0 ? '' : xlDate(r[C.rec]);
    if (d && (!g.date || d < g.date)) g.date = d;
    if (rc && rc > g.rec) g.rec = rc;
    g.mach = g.mach || get(r, C.mach); g.type = g.type || get(r, C.type).toUpperCase();
    const pn = get(r, C.panne) || get(r, C.panne + 1); if (pn.length > g.panne.length) g.panne = pn;
    [[g.trav, get(r, C.trav)], [g.agents, get(r, C.agent)], [g.etats, get(r, C.etat).toUpperCase()]].forEach(([a, v]) => { if (v && !a.includes(v)) a.push(v); });
    by.set(n, g);
  }
  return [...by.values()].filter(g => g.date).map(g => {
    const ann = g.etats.length && g.etats.every(e => e.startsWith('ANNUL')), sol = !ann && !!g.rec;
    return { id: 'gm' + g.n, type: 'bon', date: g.date, machine: g.mach, bt: g.n, typeInt: TYPE_SYS[g.type] || (g.type ? cap(g.type.replace(/_/g, ' ')) : ''),
      description: (g.panne || '(sans description)').slice(0, 2000), action: g.trav.join(' / ').slice(0, 2000), intervenant: g.agents.join(', ').slice(0, 300),
      etatBon: ann ? 'Annulé' : sol ? 'Soldé' : 'En cours', dateSolde: sol ? (g.rec < g.date ? g.date : g.rec) : '' };
  });
}
/* « Indicateur défauts par machine »: per day, défauts by type, total, bobines (taux = total / bobines) */
function sysDefauts(rows) {
  const out = [];
  rows.forEach((r, i) => {
    const H = r.map(normH), iT = H.indexOf('total'), iB = H.findIndex(h => /^(nbr?|nombre)( de)? bobines?$/.test(h));
    if (iT < 0 || iB < 0) return;
    let mach = '';
    for (let k = i; k >= Math.max(0, i - 5) && !mach; k--) { const rr = rows[k], ti = rr.findIndex(c => /indicateur defauts? par machine/.test(normH(c))); if (ti >= 0) mach = rr.slice(ti + 1).map(c => String(c ?? '').trim()).find(Boolean) || ''; }
    const types = [];
    for (let k = i + 1; k < rows.length; k++) {
      const rr = rows[k], h0 = rr.findIndex(c => c !== null && c !== undefined && String(c).trim() !== '');
      if (h0 < 0) continue;
      if (normH(rr[h0]) === 'total' || rr.some(c => normH(c) === 'nbr bobine')) break;
      const date = xlDate(rr[h0]); if (!date || h0 >= iT) continue;
      if (!types.length) for (let c = h0 + 1; c < iT; c++) if (String(r[c] ?? '').trim()) types.push([c, cap(String(r[c]).trim())]);
      const tot = num(rr[iT]), bob = num(rr[iB]); if (!tot && !bob) continue;
      const lines = types.flatMap(([c, t]) => Array.from({ length: Math.min(200, Math.max(0, Math.round(num(rr[c])))) }, () => ({ a: '', b: '', t, m: '', o: '' })));
      out.push({ id: 'gd' + idPart(mach) + date.replace(/-/g, ''), type: 'defm', date, machine: mach, nbBobines: String(bob), nbDefauts: String(tot),
        details: lines.length === tot && lines.length <= 200 && lines.length ? JSON.stringify(lines) : '', observations: lines.length !== tot ? types.map(([c, t]) => num(rr[c]) ? t + ' ×' + num(rr[c]) : '').filter(Boolean).join(' · ') : '' });
    }
  });
  return out.length ? out : null;
}
/* every sheet of every file: what it is, and the entries found */
const sysParse = sheets => sheets.map(sh => { const iv = sysInterventions(sh.rows), df = iv ? null : sysDefauts(sh.rows); return { name: sh.name, kind: iv ? 'interventions' : df ? 'defauts' : '', recs: iv || df || [] }; });
/* keep what was added in the application (photo, nature, report…) when the system gives the same entry again */
function sysMerge(imp, ex) {
  if (!ex) return imp;
  if (imp.type === 'bon') {
    const n = Object.assign({}, ex, imp, { action: imp.action || ex.action || '', intervenant: imp.intervenant || ex.intervenant || '', typeInt: imp.typeInt || ex.typeInt || '' });
    if (imp.etatBon === 'En cours' && ex.etatBon) { n.etatBon = ex.etatBon; n.dateSolde = ex.dateSolde || ''; }
    return n;
  }
  const n = Object.assign({}, ex, imp, { observations: imp.observations || ex.observations || '' });
  const old = defLines(ex.details), nw = defLines(imp.details);
  if (old.some(l => l.a || l.b || l.m || l.o)) {
    if (!nw.length) { n.details = ex.details; n.nbDefauts = ex.nbDefauts; }
    else { const used = new Set(); n.details = JSON.stringify(nw.map(l => { const k = old.findIndex((o, j) => !used.has(j) && o.t.toLowerCase() === l.t.toLowerCase()); if (k < 0) return l; used.add(k); return old[k]; })); }
  }
  return n;
}

/* duplicates: same N° BT on the same machine (pannes), same machine and day (défauts) */
const btKey = s => String(s ?? '').toUpperCase().replace(/\s+/g, '');
const dupKey = r => r.type === 'bon' && btKey(r.bt) ? 'b|' + machKey(r.machine) + '|' + btKey(r.bt) : r.type === 'defm' ? 'd|' + machKey(r.machine) + '|' + r.date : '';
const isSys = id => /^g[md]/.test(id);
/* the oldest entry is kept (an entry typed in the application before the one of the system) */
const oldest = a => [...a].sort((x, y) => String(x.createdAt || '9').localeCompare(String(y.createdAt || '9')) || isSys(x.id) - isSys(y.id) || x.id.localeCompare(y.id))[0];
const blank = v => v === undefined || v === null || v === '';
/* fields missing in the kept entry are taken from its duplicates; for défauts, the completed detail lines of all of them */
function fillFrom(keep, others) {
  const n = Object.assign({}, keep);
  others.forEach(o => Object.keys(o).forEach(k => { if (blank(n[k]) && !blank(o[k])) n[k] = o[k]; }));
  if (keep.type === 'defm') { const L = [keep, ...others].flatMap(o => defLines(o.details)), done = L.filter(l => l.a || l.b || l.m || l.o); if (done.length) n.details = JSON.stringify((done.length >= defLines(keep.details).length ? done : defLines(keep.details)).slice(0, 200)); }
  return n;
}
const sigOf = r => JSON.stringify(Object.keys(r).filter(k => !['updatedAt', 'updatedBy', 'createdAt', 'by', 'statut', 'taux', 'id'].includes(k) && !blank(r[k])).sort().map(k => [k, r[k]]));
/* what an import changes: imports = entries read in the files (machine already matched), existing = entries already saved.
   put: entries to write; del: entries to take away ({ id, machine, date }) */
function sysPlan(imports, existing) {
  const byId = new Map(existing.map(r => [r.id, r])), byKey = new Map(), used = new Set(), put = [], del = [];
  existing.forEach(r => { const k = dupKey(r); if (k) byKey.set(k, [...(byKey.get(k) || []), r]); });
  let add = 0, upd = 0, same = 0, dup = 0;
  const drop = (o, keep) => { del.push({ id: o.id, machine: o.machine, date: o.date, photo: o.photo && o.photo !== keep.photo ? o.photo : '' }); dup++; };
  for (const imp of imports) {
    const k = dupKey(imp), cand = [...new Map([...(byId.has(imp.id) ? [byId.get(imp.id)] : []), ...(k ? byKey.get(k) || [] : [])].filter(r => !used.has(r.id)).map(r => [r.id, r])).values()];
    if (!cand.length) { put.push(normalize(Object.assign({}, imp))); add++; continue; }
    cand.forEach(r => used.add(r.id));
    const keep = oldest(cand), others = cand.filter(r => r !== keep), base = fillFrom(keep, others);
    const n = normalize(sysMerge(Object.assign({}, imp, { id: keep.id }), base));
    others.forEach(o => drop(o, n));
    if (n.date.slice(0, 7) !== keep.date.slice(0, 7)) del.push({ id: keep.id, machine: keep.machine, date: keep.date, photo: '' });
    if (!others.length && sigOf(n) === sigOf(keep)) same++; else { put.push(n); upd++; }
  }
  /* other duplicates already saved: same panne twice, or the same day of défauts typed twice with the same figures */
  const groups = new Map();
  existing.filter(r => !used.has(r.id) && dupKey(r)).forEach(r => { const k = dupKey(r) + (r.type === 'defm' ? '|' + (r.poste || '') + '|' + num(r.nbBobines) + '|' + num(r.nbDefauts) : ''); groups.set(k, [...(groups.get(k) || []), r]); });
  groups.forEach(g => { if (g.length < 2) return; const keep = oldest(g), others = g.filter(r => r !== keep), n = normalize(fillFrom(keep, others)); others.forEach(o => drop(o, n)); if (sigOf(n) !== sigOf(keep)) put.push(n); });
  return { put, del, add, upd, same, dup };
}

/* machine base pasted from Excel (columns Zone, Agent technique, Machine). Rows with no agent (N/A) are skipped. */
function parseBase(text) {
  const rows = [], skipped = [], dup = [], bad = [], seen = new Map();
  String(text || '').split(/\r?\n/).forEach((line, i) => {
    if (!line.trim()) return;
    let c = line.split('\t');
    if (c.length < 3) c = line.split(/\s*[;|]\s*/);
    c = c.map(x => x.replace(/\s+/g, ' ').trim());
    if (c.length < 3) { bad.push(i + 1); return; }
    const [z, a0, m] = [c[0].toUpperCase(), c[1], c.slice(2).join(' ').trim().toUpperCase()];
    if (i === 0 && /^zone$/i.test(z) && /machine/i.test(m)) return;
    if (!m || m.includes('/') || m.length > 60 || /^__.*__$/.test(m) || m === '.' || m === '..') { bad.push(i + 1); return; }
    const a = /^(n\/?a|-|néant|aucun)?$/i.test(a0) ? '' : a0.toUpperCase();
    if (!a) { if (!skipped.includes(m)) skipped.push(m); return; }
    if (seen.has(m)) { const o = seen.get(m); if ((o.z !== z || o.a !== a) && !dup.includes(m)) dup.push(m); return; }
    const r = { z, a, m }; seen.set(m, r); rows.push(r);
  });
  return { rows, skipped: skipped.filter(m => !seen.has(m)), dup, bad };
}

if (typeof module !== 'undefined') module.exports = { cleanObjMap, cleanObj, sysPlan, dupKey, readXlsx, sysParse, sysInterventions, sysDefauts, sysMerge, machineMatcher, xlDate, defLines, defTypes, tauxOf, tauxTxt, TYPES_INT, ETATS_BON, safeRec, isType, fromPanne, NATURES, parseBase, ALIAS, normPlan, bonsOf, normalize, prevDone, prevEtat, nReem, etatOf, dueOf, shown, allFields, prevPlan, DEF_PLAN, zipNoDirs, T, TORDER, DEF_MACHINES, stats, periodOf, weeksOf, buildDeck, buildXlsx, sampleRecords, monday, today, addD, isoWeek, deckPlan };
