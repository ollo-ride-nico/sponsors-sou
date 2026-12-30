// Sponsors – Sou des écoles : serveur sans dépendance (Node 22+, SQLite intégré)
'use strict';
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const xlsx = require('./xlsx.js');

const PORT = +process.env.PORT || 3000;
const DATA = process.env.DATA_DIR || path.join(__dirname, 'data');
const PUB = path.join(__dirname, 'public');
const SAUV = path.join(DATA, 'sauvegardes');
const JOUR = 86400000;
fs.mkdirSync(SAUV, { recursive: true });

/* ================= Base ================= */
const STATUTS = ['À demander', 'Réservé', 'Demandé', 'À relancer', 'Accepté', 'Refusé'];
const TYPES = ['Lot', 'Encart publicitaire', 'Don en argent'];
const DOCUMENTS = ['Aucun', 'Facture', 'Reçu fiscal'];
const MODES = ['Espèces', 'Chèque', 'Virement', 'Autre'];
// clé interne -> titre de colonne (les mêmes titres que dans le Google Sheet)
const COL = {
  id: 'ID', nom: 'Nom', commune: 'Commune', contact: 'Contact', tel: 'Téléphone', email: 'E-mail',
  commentaire: 'Commentaire', derniere: 'Dernière participation',
  benevole: 'Bénévole', statut: 'Statut', dateResa: 'Date réservation', dateDemande: 'Date demande',
  dateReponse: 'Date réponse', types: 'Type de don',
  lotDesc: 'Lot - description', lotQte: 'Lot - quantité', lotValeur: 'Lot - valeur estimée (€)', lotRecupere: 'Lot récupéré',
  montantEncart: 'Encart - montant (€)', logoRecu: 'Encart - logo reçu', montantDon: 'Don - montant (€)',
  paye: 'Payé', modePaiement: 'Mode de paiement', document: 'Document demandé',
  commentaireReponse: 'Commentaire réponse', modifie: 'Modifié le'
};
const CLES = Object.keys(COL);
const DATES = ['dateResa', 'dateDemande', 'dateReponse', 'modifie'];
const NOMBRES = ['lotQte', 'lotValeur', 'montantEncart', 'montantDon'];
const SUIVI = ['benevole', 'dateResa', 'dateDemande', 'dateReponse', 'types', 'lotDesc', 'lotQte', 'lotValeur',
  'lotRecupere', 'montantEncart', 'logoRecu', 'montantDon', 'paye', 'modePaiement', 'document', 'commentaireReponse'];
const MAX = { nom: 100, commune: 80, contact: 200, tel: 40, email: 120, commentaire: 1000, derniere: 1000, benevole: 40, lotDesc: 300, commentaireReponse: 1000 };

const db = new DatabaseSync(path.join(DATA, 'sponsors.sqlite'));
db.exec(`
PRAGMA journal_mode=WAL;
PRAGMA busy_timeout=5000;
CREATE TABLE IF NOT EXISTS sponsors(id TEXT PRIMARY KEY, ${CLES.slice(1).map(k => k + " DEFAULT ''").join(', ')});
CREATE TABLE IF NOT EXISTS historique(n INTEGER PRIMARY KEY AUTOINCREMENT, at INTEGER, prenom TEXT, sponsor TEXT, action TEXT, detail TEXT);
CREATE TABLE IF NOT EXISTS archives(id INTEGER PRIMARY KEY AUTOINCREMENT, nom TEXT, at INTEGER, donnees TEXT);
CREATE TABLE IF NOT EXISTS reglages(k TEXT PRIMARY KEY, v TEXT);
CREATE TABLE IF NOT EXISTS users(id TEXT PRIMARY KEY, nom TEXT, login TEXT UNIQUE, hash TEXT, salt TEXT, at INTEGER);
CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY, user_id TEXT, at INTEGER);
`);
const q = (sql, ...p) => db.prepare(sql).all(...p);
const one = (sql, ...p) => db.prepare(sql).get(...p);
const run = (sql, ...p) => db.prepare(sql).run(...p);
/** Tout ou rien : si la fonction échoue ou répond { ok: false }, rien n'est enregistré. */
function tx(fn) {
  db.exec('BEGIN IMMEDIATE');
  try {
    const r = fn();
    db.exec(r && r.ok === false ? 'ROLLBACK' : 'COMMIT');
    return r;
  } catch (e) { db.exec('ROLLBACK'); throw e; }
}
const reglage = k => one('SELECT v FROM reglages WHERE k=?', k)?.v ?? '';
const regler = (k, v) => run('INSERT OR REPLACE INTO reglages VALUES(?,?)', k, String(v));
const nouvelleCle = () => crypto.randomBytes(12).toString('hex');
if (!reglage('cle')) regler('cle', nouvelleCle());
const param = () => ({ evenement: reglage('evenement') || 'Sponsors', dateLimite: +reglage('dateLimite') || '', relanceJours: +reglage('relanceJours') || 10 });
const journal = (prenom, sponsor, action, detail = '') => run('INSERT INTO historique(at,prenom,sponsor,action,detail) VALUES(?,?,?,?,?)', Date.now(), prenom, sponsor, action, detail);

const lireSponsor = id => one('SELECT * FROM sponsors WHERE id=?', String(id ?? ''));
const lireTous = () => q('SELECT * FROM sponsors ORDER BY id');
const ecrireSponsor = o => run(`INSERT OR REPLACE INTO sponsors(${CLES.join(',')}) VALUES(${CLES.map(() => '?').join(',')})`, ...CLES.map(k => o[k] ?? ''));
const vierge = () => Object.fromEntries(CLES.map(k => [k, k === 'statut' ? 'À demander' : '']));
const idSuivant = () => 'S' + String(Math.max(0, ...q('SELECT id FROM sponsors').map(x => +(/^S(\d+)$/.exec(x.id) || [0, 0])[1])) + 1).padStart(3, '0');

/* ================= Sauvegardes ================= */
const horodatage = () => new Date().toLocaleString('sv-SE', { timeZone: 'Europe/Paris' }).replace(' ', '_').replace(/:/g, '-');
const listeSauvegardes = () => fs.readdirSync(SAUV).filter(f => /^[\w-]+\.sqlite$/.test(f)).map(f => ({ f, at: fs.statSync(path.join(SAUV, f)).mtimeMs })).sort((a, b) => b.at - a.at);
function sauvegarder(motif) {
  let f = `${horodatage()}_${motif}.sqlite`;
  for (let i = 2; fs.existsSync(path.join(SAUV, f)); i++) f = `${horodatage()}_${motif}-${i}.sqlite`;
  db.prepare('VACUUM INTO ?').run(path.join(SAUV, f));
  for (const vieux of listeSauvegardes().slice(40)) fs.rmSync(path.join(SAUV, vieux.f), { force: true });
  return f;
}
function sauvegardeDuJour() {
  try {
    const d = listeSauvegardes().find(x => x.f.includes('_auto'));
    if ((!d || Date.now() - d.at > 20 * 3600000) && one('SELECT 1 x FROM sponsors')) sauvegarder('auto');
    run('DELETE FROM sessions WHERE at < ?', Date.now() - 90 * JOUR);
  } catch (e) { console.error('Sauvegarde automatique impossible :', e.message); }
}

/* ================= Outils ================= */
const texte = (x, max = 200) => String(x ?? '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
const nombre = x => {
  if (x === null || x === undefined || String(x).trim() === '') return null;
  const n = Number(String(x).replace(/\s/g, '').replace('€', '').replace(',', '.'));
  return Number.isFinite(n) ? Math.round(n * 100) / 100 : null;
};
const finPhrase = s => /[.!?]$/.test(s) ? s : s + '.';
const euros = n => String(n).replace('.', ',') + ' €';
const sansAccent = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
const cleNom = s => sansAccent(s).toLowerCase().replace(/\s+/g, ' ').trim();
const memePersonne = (a, b) => cleNom(a) === cleNom(b);
const normNom = s => sansAccent(s).toLowerCase().replace(/[^a-z0-9]+/g, ' ').replace(/\b(le|la|les|l|de|du|des|d|et|chez|sarl|sas|eurl)\b/g, ' ').replace(/ /g, '');
function levenshtein(a, b) {
  let p = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const c = [i];
    for (let j = 1; j <= b.length; j++) c[j] = Math.min(p[j] + 1, c[j - 1] + 1, p[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    p = c;
  }
  return p[b.length];
}
/** Vrai si deux noms se ressemblent (même nom, l'un contient l'autre, ou 1-2 lettres d'écart). */
function ressemble(a, b) {
  const x = normNom(a), y = normNom(b);
  if (!x || !y) return false;
  if (x === y) return true;
  if (Math.min(x.length, y.length) >= 4 && (x.includes(y) || y.includes(x))) return true;
  return levenshtein(x, y) <= (Math.max(x.length, y.length) >= 8 ? 2 : 1);
}
const semblables = (nom, sauf) => lireTous().filter(s => s.id !== sauf && ressemble(s.nom, nom)).map(s => s.nom + (s.commune ? ` (${s.commune})` : ''));
/** 'AAAA-MM-JJ' -> minuit à Paris, en ms ; null si la date n'existe pas. */
function jourVersMs(s) {
  const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(String(s || ''));
  if (!m) return null;
  const u = Date.UTC(+m[1], m[2] - 1, +m[3]);
  return new Date(u).toISOString().slice(0, 10) === m[0] ? xlsx.parisVersMs(u) : null;
}

/* ================= Appli des bénévoles (la clé est vérifiée à chaque appel) ================= */
function cleValide(cle) {
  const a = crypto.createHash('sha256').update(String(cle ?? '')).digest(), b = crypto.createHash('sha256').update(reglage('cle')).digest();
  return crypto.timingSafeEqual(a, b);
}

function appliqueReponse(s, d) {
  const rep = String(d.reponse || '');
  if (!['Accepté', 'Refusé', 'À relancer'].includes(rep)) return 'Choisissez : Accepté, Refusé ou À relancer.';
  for (const k of ['types', 'lotDesc', 'lotQte', 'lotValeur', 'lotRecupere', 'montantEncart', 'logoRecu', 'montantDon', 'paye', 'modePaiement', 'document']) s[k] = '';
  s.statut = rep;
  s.commentaireReponse = texte(d.commentaire, 1000);
  if (rep !== 'Accepté') return '';
  const types = TYPES.filter(x => Array.isArray(d.types) && d.types.includes(x));
  if (!types.length) return 'Cochez au moins un type de participation (lot, encart ou don).';
  s.types = types.join(', ');
  if (types.includes('Lot')) {
    s.lotDesc = texte(d.lotDesc, 300);
    if (!s.lotDesc) return 'Décrivez le lot.';
    const n = nombre(d.lotQte);
    if (n === null || n < 1) return 'Indiquez la quantité de lots (1 ou plus).';
    s.lotQte = n;
    s.lotValeur = nombre(d.lotValeur) ?? '';
    s.lotRecupere = d.lotRecupere ? 'Oui' : 'Non';
  }
  if (types.includes('Encart publicitaire')) {
    const n = nombre(d.montantEncart);
    if (n === null || n <= 0) return 'Indiquez le montant de l’encart en €.';
    s.montantEncart = n;
    s.logoRecu = d.logoRecu ? 'Oui' : 'Non';
  }
  if (types.includes('Don en argent')) {
    const n = nombre(d.montantDon);
    if (n === null || n <= 0) return 'Indiquez le montant du don en €.';
    s.montantDon = n;
  }
  if (types.some(x => x !== 'Lot')) {
    s.paye = d.paye ? 'Oui' : 'Non';
    s.modePaiement = MODES.includes(d.modePaiement) ? d.modePaiement : '';
  }
  s.document = DOCUMENTS.includes(d.document) ? d.document : 'Aucun';
  return '';
}

/** Texte court : « 2 × bons d'achat (~30 €) ; encart publicitaire 50 € ». */
function resumeDon(s) {
  const t = String(s.types), m = [];
  if (t.includes('Lot')) m.push((s.lotQte && s.lotQte !== 1 ? s.lotQte + ' × ' : '') + (s.lotDesc || 'lot') + (s.lotValeur !== '' ? ` (~${euros(s.lotValeur)})` : ''));
  if (t.includes('Encart')) m.push('encart publicitaire' + (s.montantEncart !== '' ? ' ' + euros(s.montantEncart) : ''));
  if (t.includes('Don')) m.push('don' + (s.montantDon !== '' ? ' ' + euros(s.montantDon) : ''));
  return m.join(' ; ') || 'participation';
}

const RPC = {
  getDonnees: () => ({ ok: true, sponsors: lireTous(), param: param(), maintenant: Date.now() }),

  agir: (prenom, id, type, donnees) => tx(() => {
    prenom = texte(prenom, 40);
    if (!prenom) return { ok: false, message: 'Indiquez votre prénom avant de continuer.' };
    const s = lireSponsor(id);
    if (!s) return { ok: false, message: 'Ce sponsor n’existe plus (supprimé par le bureau ?).' };
    const ko = message => ({ ok: false, message });
    const now = Date.now(), aMoi = !!s.benevole && memePersonne(s.benevole, prenom), repondu = s.statut === 'Accepté' || s.statut === 'Refusé';
    let action, detail = '';
    if (type === 'reserver') {
      if (s.benevole && !aMoi) return ko('Déjà pris par ' + finPhrase(s.benevole));
      if (aMoi) return { ok: true, message: `Vous vous occupez déjà de ${s.nom}.` };
      if (repondu) return ko(`${s.nom} a déjà répondu (${s.statut}).`);
      Object.assign(s, { benevole: prenom, statut: 'Réservé', dateResa: now });
      action = 'Je m’en occupe';
    } else if (type === 'demande') {
      if (s.benevole && !aMoi) return ko('Ce sponsor est suivi par ' + finPhrase(s.benevole));
      if (repondu) return ko(`${s.nom} a déjà répondu (${s.statut}).`);
      Object.assign(s, { benevole: prenom, statut: 'Demandé', dateResa: s.dateResa || now, dateDemande: now });
      action = 'J’ai demandé';
    } else if (type === 'reponse') {
      if (s.benevole && !aMoi) return ko('Ce sponsor est suivi par ' + finPhrase(s.benevole));
      const err = appliqueReponse(s, donnees || {});
      if (err) return ko(err);
      Object.assign(s, { benevole: prenom, dateResa: s.dateResa || now, dateDemande: s.dateDemande || now, dateReponse: now });
      action = 'Réponse : ' + s.statut;
      detail = s.statut === 'Accepté' ? resumeDon(s) : s.commentaireReponse;
    } else if (type === 'liberer') {
      if (!s.benevole) return { ok: true, message: s.nom + ' est déjà libre.' };
      if (!aMoi) return ko('Ce sponsor est suivi par ' + finPhrase(s.benevole));
      if (repondu) return ko(s.nom + ' a déjà répondu. Pour changer, prévenez le bureau.');
      for (const k of SUIVI) s[k] = '';
      s.statut = 'À demander';
      action = 'Je ne peux plus (sponsor libéré)';
    } else return ko('Action inconnue.');
    s.modifie = now;
    ecrireSponsor(s);
    journal(prenom, s.nom, action, detail);
    return { ok: true, sponsor: s };
  }),

  ajouterSponsor: (prenom, d, forcer) => tx(() => {
    prenom = texte(prenom, 40);
    if (!prenom) return { ok: false, message: 'Indiquez votre prénom avant de continuer.' };
    d = d || {};
    const s = vierge();
    for (const k of ['nom', 'commune', 'contact', 'tel', 'email', 'commentaire']) s[k] = texte(d[k], MAX[k]);
    if (!s.nom) return { ok: false, message: 'Le nom du sponsor est obligatoire.' };
    const l = semblables(s.nom);
    if (l.length && !forcer) return { ok: false, semblables: l };
    s.id = idSuivant(); s.modifie = Date.now();
    ecrireSponsor(s);
    journal(prenom, s.nom, 'Ajout du sponsor', l.length ? 'Ajouté malgré un nom ressemblant : ' + l.join(', ') : '');
    return { ok: true, id: s.id };
  })
};

/* ================= Export et import Excel ================= */
const versCellule = (k, v) => v === '' ? '' : DATES.includes(k) ? { ms: +v } : v;
const ongletSponsors = (nom, liste) => ({ nom, lignes: [Object.values(COL), ...liste.map(s => CLES.map(k => versCellule(k, s[k] ?? '')))], largeurs: CLES.map(k => ({ id: 8, nom: 28, contact: 30, email: 30, commentaire: 40, derniere: 40, lotDesc: 30, commentaireReponse: 40 }[k] || 17)) });
const nomOngletLibre = (nom, pris) => { let n = nom.replace(/[[\]:*?/\\]/g, '-').slice(0, 31), i = 2; while (pris.has(n.toLowerCase())) n = nom.replace(/[[\]:*?/\\]/g, '-').slice(0, 26) + ` (${i++})`; pris.add(n.toLowerCase()); return n; };
function classeur() {
  const p = param(), pris = new Set(['sponsors', 'historique', 'paramètres']);
  return xlsx.ecrire([
    ongletSponsors('Sponsors', lireTous()),
    { nom: 'Historique', lignes: [['Date', 'Prénom', 'Sponsor', 'Action', 'Détail'], ...q('SELECT * FROM historique ORDER BY n').map(h => [h.at ? { ms: h.at } : '', h.prenom, h.sponsor, h.action, h.detail])], largeurs: [18, 16, 28, 32, 60] },
    { nom: 'Paramètres', lignes: [['Paramètre', 'Valeur'], ['Événement', p.evenement], ['Date limite', p.dateLimite ? { ms: p.dateLimite, jour: true } : ''], ['Relance après (jours)', p.relanceJours]], largeurs: [26, 30] },
    ...q('SELECT * FROM archives ORDER BY id').map(a => ongletSponsors(nomOngletLibre(a.nom, pris), JSON.parse(a.donnees)))
  ]);
}

/** Lit un export du Google Sheet (ou de cette appli). Ne devine rien : tout ce qui est douteux est signalé. */
function analyser(buf) {
  const f = xlsx.lire(buf), sig = [];
  if (!f.Sponsors) throw new Error('Onglet « Sponsors » introuvable dans ce fichier.');
  const liste = (nomOnglet, lignes) => {
    const h = (lignes[0] || []).map(x => String(x).trim()), idx = Object.fromEntries(CLES.map(k => [k, h.indexOf(COL[k])]));
    const manque = CLES.filter(k => idx[k] < 0).map(k => COL[k]);
    if (manque.length) throw new Error(`Colonnes introuvables dans « ${nomOnglet} » : ${manque.join(', ')}`);
    const inconnues = h.filter(x => x && !Object.values(COL).includes(x));
    if (inconnues.length) sig.push(`Onglet « ${nomOnglet} » : colonnes ajoutées non reprises : ${inconnues.join(', ')}`);
    const vus = new Set(), res = [];
    let max = 0;
    for (const l of lignes.slice(1)) max = Math.max(max, +(/^S(\d+)$/.exec(String(l[idx.id] ?? '')) || [0, 0])[1]);
    lignes.slice(1).forEach((l, i) => {
      const ou = `Onglet « ${nomOnglet} », ligne ${i + 2}`;
      if (!l.some((x, c) => x !== '' && c !== idx.statut)) return;
      const s = vierge();
      for (const k of CLES) {
        let v = l[idx[k]] ?? '';
        if (typeof v === 'string') v = v.trim();
        if (v === '') continue;
        if (DATES.includes(k)) { if (typeof v === 'number') s[k] = xlsx.serieVersMs(v); else sig.push(`${ou} : « ${COL[k]} » illisible (« ${v} »), laissée vide`); }
        else if (NOMBRES.includes(k)) { const n = nombre(v); if (n !== null) s[k] = n; else sig.push(`${ou} : « ${COL[k]} » n’est pas un nombre (« ${v} »), laissé vide`); }
        else if (k === 'tel' && typeof v === 'number') { s.tel = '0' + v; sig.push(`${ou} : téléphone stocké en nombre, 0 remis au début (${s.tel}), à vérifier`); }
        else s[k] = String(v);
      }
      if (!s.nom) { sig.push(`${ou} : pas de nom, ligne non reprise`); return; }
      if (!STATUTS.includes(s.statut)) { sig.push(`${ou} (${s.nom}) : statut inconnu « ${s.statut} », mis à « À demander »`); s.statut = 'À demander'; }
      if (!s.id || vus.has(s.id)) { const a = s.id; s.id = 'S' + String(++max).padStart(3, '0'); sig.push(`${ou} (${s.nom}) : ${a ? 'ID en double ' + a : 'ID vide'}, nouvel ID ${s.id}`); }
      if (s.statut !== 'À demander' && !s.benevole) sig.push(`${ou} (${s.nom}) : statut « ${s.statut} » mais aucun bénévole`);
      if (s.statut === 'À demander' && s.benevole) sig.push(`${ou} (${s.nom}) : bénévole « ${s.benevole} » mais statut « À demander »`);
      vus.add(s.id); res.push(s);
    });
    return res;
  };
  const sponsors = liste('Sponsors', f.Sponsors);
  const historique = (f.Historique || []).slice(1).filter(l => l.some(x => x !== '')).map((l, i) => {
    const at = typeof l[0] === 'number' ? xlsx.serieVersMs(l[0]) : null;
    if (at === null) sig.push(`Onglet « Historique », ligne ${i + 2} : date illisible`);
    return [at, ...[1, 2, 3, 4].map(c => String(l[c] ?? ''))];
  });
  const p = {};
  for (const l of f['Paramètres'] || []) {
    const n = cleNom(l[0]), v = l[1] ?? '';
    if (n.startsWith('evenement') && v !== '') p.evenement = texte(v, 80);
    if (n.startsWith('date limite') && v !== '') {
      const t = /^(\d\d)\/(\d\d)\/(\d{4})$/.exec(String(v).trim());
      const ms = typeof v === 'number' ? xlsx.serieVersMs(v) : t ? jourVersMs(`${t[3]}-${t[2]}-${t[1]}`) : null;
      if (ms) p.dateLimite = ms; else sig.push(`Date limite illisible (« ${v} »)`);
    }
    if (n.startsWith('relance') && +v > 0) p.relanceJours = +v;
  }
  for (const k of ['evenement', 'dateLimite']) if (!p[k]) sig.push(`Paramètre « ${k === 'evenement' ? 'Événement' : 'Date limite'} » absent du fichier`);
  const archives = [];
  for (const nom of Object.keys(f)) {
    if (['Sponsors', 'Historique', 'Paramètres'].includes(nom)) continue;
    if (nom.startsWith('Archive')) archives.push({ nom, donnees: liste(nom, f[nom]) });
    else sig.push(`Onglet « ${nom} » non repris (l’appli ne l’utilise pas)`);
  }
  return { sponsors, historique, param: p, archives, signalements: sig };
}
const parStatut = l => Object.fromEntries(STATUTS.map(s => [s, l.filter(x => x.statut === s).length]).filter(x => x[1]));

/* ================= HTTP ================= */
const send = (res, code, obj) => { res.writeHead(code, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' }); res.end(JSON.stringify(obj)); };
class Refus extends Error { constructor(code, m) { super(m); this.code = code; } }
const brut = (req, max) => new Promise((ok, ko) => {
  let n = 0; const c = [];
  req.on('data', d => { n += d.length; if (n > max) { ko(new Refus(413, 'Fichier trop gros.')); req.resume(); } else c.push(d); });
  req.on('end', () => ok(Buffer.concat(c))); req.on('error', ko);
});
const json = async req => { const b = await brut(req, 2e5); let o; try { o = JSON.parse(b.toString() || '{}'); } catch { throw new Refus(400, 'Demande illisible.'); } return o && typeof o === 'object' ? o : {}; };
const jeton = req => (/(?:^|;\s*)sid=([a-f0-9]{64})/.exec(req.headers.cookie || '') || [])[1] || '';
const hacher = t => crypto.createHash('sha256').update(t).digest('hex');
const userOf = req => { const t = jeton(req); return t ? one('SELECT u.id,u.nom,u.login FROM sessions s JOIN users u ON u.id=s.user_id WHERE s.token=? AND s.at>?', hacher(t), Date.now() - 90 * JOUR) || null : null; };
const secure = req => String(req.headers['x-forwarded-proto'] || '').startsWith('https') ? '; Secure' : '';
const hash = (pw, salt) => new Promise((ok, ko) => crypto.scrypt(pw, salt, 64, (e, k) => e ? ko(e) : ok(k.toString('hex'))));
function ouvrirSession(req, res, id) {
  const t = crypto.randomBytes(32).toString('hex');
  run('INSERT INTO sessions VALUES(?,?,?)', hacher(t), id, Date.now());
  res.setHeader('set-cookie', `sid=${t}; Path=/; HttpOnly; SameSite=Strict; Max-Age=${90 * 86400}${secure(req)}`);
}
async function creerUser(b) {
  const nom = texte(b.nom, 40), login = texte(b.login, 40).toLowerCase(), pw = String(b.pass || '');
  if (!nom || !login || pw.length < 8) throw new Refus(400, 'Il faut un nom, un identifiant et un mot de passe de 8 caractères minimum.');
  const salt = crypto.randomBytes(16).toString('hex');
  return { id: crypto.randomUUID(), nom, login, hash: await hash(pw, salt), salt };
}
const insererUser = u => run('INSERT INTO users VALUES(?,?,?,?,?,?)', u.id, u.nom, u.login, u.hash, u.salt, Date.now());
// Mots de passe faux : après 8 essais sur un identifiant, on bloque 15 minutes
const echecs = new Map();

async function bureau(req, res, p, url) {
  const m = req.method, me = userOf(req);
  if (p === 'etat' && m === 'GET') return send(res, 200, { me, premier: !one('SELECT 1 x FROM users') });
  if (p === 'premier' && m === 'POST') {
    const u = await creerUser(await json(req));
    if (one('SELECT 1 x FROM users')) throw new Refus(403, 'Le premier accès existe déjà.');
    insererUser(u); ouvrirSession(req, res, u.id);
    return send(res, 200, { ok: true });
  }
  if (p === 'connexion' && m === 'POST') {
    const b = await json(req), login = texte(b.login, 40).toLowerCase(), e = echecs.get(login);
    if (e && e.n >= 8 && Date.now() - e.at < 900000) throw new Refus(429, 'Trop d’essais. Réessayez dans 15 minutes.');
    const u = one('SELECT * FROM users WHERE login=?', login);
    const h = await hash(String(b.pass || '').slice(0, 200), u ? u.salt : 'x');
    if (!u || !crypto.timingSafeEqual(Buffer.from(h), Buffer.from(u.hash))) {
      if (echecs.size > 5000) echecs.clear();
      echecs.set(login, { n: e && Date.now() - e.at < 900000 ? e.n + 1 : 1, at: Date.now() });
      await new Promise(r => setTimeout(r, 800));
      throw new Refus(401, 'Identifiant ou mot de passe incorrect.');
    }
    echecs.delete(login); ouvrirSession(req, res, u.id);
    return send(res, 200, { ok: true });
  }
  if (!me) throw new Refus(401, 'Connectez-vous.');
  const signe = me.nom + ' (bureau)';

  if (p === 'deconnexion' && m === 'POST') {
    run('DELETE FROM sessions WHERE token=?', hacher(jeton(req)));
    res.setHeader('set-cookie', 'sid=; Path=/; HttpOnly; SameSite=Strict; Max-Age=0' + secure(req));
    return send(res, 200, { ok: true });
  }
  if (p === 'donnees' && m === 'GET') return send(res, 200, {
    me, sponsors: lireTous(), param: param(), cle: reglage('cle'),
    historique: q('SELECT * FROM historique ORDER BY n DESC LIMIT 500'), nbHistorique: one('SELECT COUNT(*) c FROM historique').c,
    archives: q('SELECT id,nom,at FROM archives ORDER BY id DESC'), users: q('SELECT id,nom,login FROM users ORDER BY at'),
    sauvegardes: listeSauvegardes(), listes: { STATUTS, TYPES, DOCUMENTS, MODES }
  });

  if (p === 'sponsor' && m === 'POST') {   // création, ou correction des seuls champs envoyés
    const b = await json(req), ch = b.champs || {};
    return send(res, 200, tx(() => {
      const s = b.id ? lireSponsor(b.id) : vierge();
      if (!s) return { ok: false, message: 'Ce sponsor n’existe plus.' };
      if (b.id && String(s.modifie) !== String(b.modifie ?? '')) return { ok: false, conflit: true, message: `« ${s.nom} » vient d’être modifié par quelqu’un d’autre. Rien n’a été enregistré : rouvrez la fiche pour voir la dernière version.` };
      const change = [];
      for (const k of CLES) {
        if (!(k in ch) || k === 'id' || k === 'modifie') continue;
        const v = ch[k]; let x;
        if (DATES.includes(k)) { x = v === '' ? '' : jourVersMs(v); if (x === null) return { ok: false, message: `${COL[k]} : date incorrecte.` }; }
        else if (NOMBRES.includes(k)) { x = nombre(v) ?? ''; if ((x === '' && texte(v)) || x < 0) return { ok: false, message: `${COL[k]} : nombre incorrect.` }; }
        else if (k === 'types') x = TYPES.filter(t => String(v).includes(t)).join(', ');
        else x = texte(v, MAX[k] || 40);
        const permis = { statut: STATUTS, document: ['', ...DOCUMENTS], modePaiement: ['', ...MODES], lotRecupere: ['', 'Oui', 'Non'], logoRecu: ['', 'Oui', 'Non'], paye: ['', 'Oui', 'Non'] }[k];
        if (permis && !permis.includes(x)) return { ok: false, message: `${COL[k]} : valeur inconnue.` };
        if (x !== s[k]) { change.push(COL[k]); s[k] = x; }
      }
      if (!s.nom) return { ok: false, message: 'Le nom du sponsor est obligatoire.' };
      if (!b.id) {
        const l = semblables(s.nom);
        if (l.length && !b.forcer) return { ok: false, semblables: l };
        s.id = idSuivant();
      } else if (!change.length) return { ok: true, sponsor: s };
      // Un sponsor remis « À demander » doit redevenir vraiment libre
      if (s.statut === 'À demander') for (const k of SUIVI) s[k] = '';
      else if (!s.benevole) return { ok: false, message: `Indiquez le bénévole qui suit ce sponsor, ou remettez le statut « À demander ».` };
      s.modifie = Math.max(Date.now(), (+s.modifie || 0) + 1);
      ecrireSponsor(s);
      journal(signe, s.nom, b.id ? 'Correction' : 'Ajout du sponsor', b.id ? change.join(', ') : '');
      return { ok: true, sponsor: s };
    }));
  }
  if (p === 'supprimer' && m === 'POST') {
    const b = await json(req);
    return send(res, 200, tx(() => {
      const s = lireSponsor(b.id);
      if (!s) return { ok: false, message: 'Ce sponsor n’existe plus.' };
      run('DELETE FROM sponsors WHERE id=?', s.id);
      journal(signe, s.nom, 'Suppression du sponsor');
      return { ok: true };
    }));
  }
  if (p === 'parametres' && m === 'POST') {
    const b = await json(req), ev = texte(b.evenement, 80), j = nombre(b.relanceJours), d = b.dateLimite ? jourVersMs(b.dateLimite) : '';
    if (!ev || d === null || !(j >= 1)) throw new Refus(400, 'Vérifiez le nom de l’événement, la date limite et le nombre de jours.');
    tx(() => { regler('evenement', ev); regler('dateLimite', d); regler('relanceJours', j); journal(signe, '', 'Paramètres modifiés', ev); });
    return send(res, 200, { ok: true });
  }
  if (p === 'cle' && m === 'POST') {
    tx(() => { regler('cle', nouvelleCle()); journal(signe, '', 'Clé secrète changée'); });
    return send(res, 200, { ok: true });
  }
  if (p === 'campagne' && m === 'POST') {
    const b = await json(req), ev = texte(b.evenement, 80), d = b.dateLimite ? jourVersMs(b.dateLimite) : '';
    if (!ev || d === null) throw new Refus(400, 'Indiquez le nom du nouvel événement.');
    sauvegarder('avant-campagne');
    return send(res, 200, tx(() => {
      const ancien = param().evenement, base = `Archive ${ancien} ${horodatage().slice(0, 10)}`;
      let nom = base; for (let i = 2; one('SELECT 1 x FROM archives WHERE nom=?', nom); i++) nom = `${base} (${i})`;
      const l = lireTous(); let dons = 0;
      run('INSERT INTO archives(nom,at,donnees) VALUES(?,?,?)', nom, Date.now(), JSON.stringify(l));
      for (const s of l) {
        if (s.statut === 'Accepté') { s.derniere = `${ancien} : ${resumeDon(s)}`; dons++; }
        for (const k of SUIVI) s[k] = '';
        s.statut = 'À demander'; s.modifie = Date.now();
        ecrireSponsor(s);
      }
      regler('evenement', ev); regler('dateLimite', d);
      journal(signe, '', 'Nouvelle campagne', `Archive : ${nom} – ${dons} dons recopiés`);
      return { ok: true, message: `Nouvelle campagne « ${ev} » prête. ${dons} don(s) recopié(s) dans « Dernière participation ».` };
    }));
  }
  if (p === 'supprimer-archive' && m === 'POST') {
    const b = await json(req), a = one('SELECT * FROM archives WHERE id=?', +b.id || 0);
    if (!a) throw new Refus(404, 'Cette archive n’existe plus.');
    tx(() => { run('DELETE FROM archives WHERE id=?', a.id); journal(signe, '', 'Archive supprimée', a.nom); });
    return send(res, 200, { ok: true });
  }
  if (p === 'vider-historique' && m === 'POST') {
    tx(() => { run('DELETE FROM historique'); journal(signe, '', 'Historique vidé'); });
    return send(res, 200, { ok: true });
  }

  if (p === 'export' && m === 'GET') {
    const x = classeur();
    res.writeHead(200, { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'cache-control': 'no-store', 'content-disposition': `attachment; filename="Sponsors_${horodatage().slice(0, 10)}.xlsx"` });
    return res.end(x);
  }
  if (p === 'import' && m === 'POST') {
    const buf = await brut(req, 15e6);
    let a;
    try { a = analyser(buf); } catch (e) { throw new Refus(400, e.constructor === Error && !e.code ? e.message : 'Ce fichier n’a pas pu être lu.'); }
    const bilan = { ok: true, sponsors: a.sponsors.length, historique: a.historique.length, archives: a.archives.length, parStatut: parStatut(a.sponsors), param: a.param, signalements: a.signalements, enBase: one('SELECT COUNT(*) c FROM sponsors').c };
    if (!a.sponsors.length) throw new Refus(400, 'Aucun sponsor dans ce fichier.');
    if (url.searchParams.get('valider') !== '1') return send(res, 200, bilan);
    if (bilan.enBase) sauvegarder('avant-import');
    tx(() => {
      db.exec('DELETE FROM sponsors; DELETE FROM historique; DELETE FROM archives;');
      a.sponsors.forEach(ecrireSponsor);
      for (const h of a.historique) run('INSERT INTO historique(at,prenom,sponsor,action,detail) VALUES(?,?,?,?,?)', ...h);
      for (const x of a.archives) run('INSERT INTO archives(nom,at,donnees) VALUES(?,?,?)', x.nom, Date.now(), JSON.stringify(x.donnees));
      for (const [k, v] of Object.entries(a.param)) regler(k, v);
      journal(signe, '', 'Import d’un fichier Excel', `${a.sponsors.length} sponsors`);
    });
    return send(res, 200, bilan);
  }
  if (p === 'restaurer' && m === 'POST') {
    const b = await json(req), s = listeSauvegardes().find(x => x.f === b.f);
    if (!s) throw new Refus(404, 'Sauvegarde introuvable.');
    sauvegarder('avant-retour');
    db.prepare('ATTACH ? AS vieux').run(path.join(SAUV, s.f));
    try {
      tx(() => {   // ni la clé ni les accès du bureau ne sont touchés
        for (const t of ['sponsors', 'historique', 'archives']) db.exec(`DELETE FROM main.${t}; INSERT INTO main.${t} SELECT * FROM vieux.${t};`);
        db.exec("INSERT OR REPLACE INTO main.reglages SELECT * FROM vieux.reglages WHERE k<>'cle'");
        journal(signe, '', 'Retour à une sauvegarde', s.f);
      });
    } finally { db.exec('DETACH vieux'); }
    return send(res, 200, { ok: true });
  }

  if (p === 'acces' && m === 'POST') {
    const u = await creerUser(await json(req));
    if (one('SELECT 1 x FROM users WHERE login=?', u.login)) throw new Refus(400, 'Cet identifiant est déjà pris.');
    insererUser(u);
    return send(res, 200, { ok: true });
  }
  if (p === 'supprimer-acces' && m === 'POST') {
    const b = await json(req);
    if (b.id === me.id) throw new Refus(400, 'Vous ne pouvez pas supprimer votre propre accès.');
    tx(() => { run('DELETE FROM sessions WHERE user_id=?', String(b.id)); run('DELETE FROM users WHERE id=?', String(b.id)); });
    return send(res, 200, { ok: true });
  }
  if (p === 'mot-de-passe' && m === 'POST') {
    const b = await json(req), u = one('SELECT * FROM users WHERE id=?', me.id);
    if (await hash(String(b.ancien || ''), u.salt) !== u.hash) throw new Refus(400, 'Le mot de passe actuel est incorrect.');
    const n = await creerUser({ nom: u.nom, login: u.login, pass: b.nouveau });
    tx(() => { run('UPDATE users SET hash=?, salt=? WHERE id=?', n.hash, n.salt, me.id); run('DELETE FROM sessions WHERE user_id=?', me.id); });
    ouvrirSession(req, res, me.id);
    return send(res, 200, { ok: true });
  }
  throw new Refus(404, 'Introuvable.');
}

const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.png': 'image/png', '.txt': 'text/plain' };
const PAGES = { '/': 'index.html', '/bureau': 'bureau.html' };
const server = http.createServer(async (req, res) => {
  res.setHeader('x-content-type-options', 'nosniff');
  res.setHeader('referrer-policy', 'no-referrer');          // la clé est dans l'adresse : ne jamais la transmettre
  res.setHeader('x-robots-tag', 'noindex, nofollow');
  res.setHeader('content-security-policy', "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'; form-action 'self'");
  try {
    const url = new URL(req.url, 'http://x'), p = url.pathname;
    if (req.method === 'POST' && req.headers.origin) {       // refuse les demandes venant d'un autre site
      let h = ''; try { h = new URL(req.headers.origin).host; } catch {}
      if (h !== req.headers.host) throw new Refus(403, 'Demande refusée.');
    }
    if (p === '/api/sante') { one('SELECT 1 x'); return send(res, 200, { ok: true }); }
    if (p === '/api/appel' && req.method === 'POST') {
      const b = await json(req), args = Array.isArray(b.args) ? b.args : [];
      if (!cleValide(args[0])) return send(res, 200, { ok: false, code: 'CLE', message: 'Ce lien n’est plus valable. Demandez le nouveau lien au bureau du Sou.' });
      if (!Object.hasOwn(RPC, b.nom)) throw new Refus(404, 'Introuvable.');
      return send(res, 200, RPC[b.nom](...args.slice(1)));
    }
    if (p.startsWith('/api/bureau/')) return await bureau(req, res, p.slice(12), url);
    if (p.startsWith('/api/')) throw new Refus(404, 'Introuvable.');
    if (p === '/manifest.webmanifest') {
      // L'icône posée sur l'écran d'accueil doit rouvrir l'appli avec la clé
      const cle = url.searchParams.get('cle') || '', deb = /^[a-f0-9]{24}$/.test(cle) ? '/?cle=' + cle : '/';
      res.writeHead(200, { 'content-type': 'application/manifest+json', 'cache-control': 'no-store' });
      return res.end(JSON.stringify({ id: '/', name: 'Sponsors – Sou des écoles', short_name: 'Sponsors', start_url: deb, scope: '/', display: 'standalone', background_color: '#1f5f8b', theme_color: '#1f5f8b', lang: 'fr', icons: [192, 512].map(n => ({ src: `/icon-${n}.png`, sizes: `${n}x${n}`, type: 'image/png', purpose: 'any' })) }));
    }
    const f = path.join(PUB, PAGES[p] || path.normalize(p));
    if (!f.startsWith(PUB + path.sep) || !fs.existsSync(f) || !fs.statSync(f).isFile()) { res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' }); return res.end('Page introuvable'); }
    res.writeHead(200, { 'content-type': MIME[path.extname(f)] || 'application/octet-stream', 'cache-control': f.endsWith('.png') ? 'public, max-age=86400' : 'no-cache' });
    res.end(fs.readFileSync(f));
  } catch (e) {
    if (res.headersSent) return res.end();
    if (e instanceof Refus) return send(res, e.code, { ok: false, message: e.message });
    console.error(e);
    send(res, 500, { ok: false, message: 'Erreur du serveur. Réessayez.' });
  }
});
sauvegardeDuJour();
setInterval(sauvegardeDuJour, 3600000).unref();
server.listen(PORT, () => console.log('Sponsors – Sou des écoles, port', PORT));
for (const s of ['SIGTERM', 'SIGINT']) process.on(s, () => { server.close(); server.closeAllConnections(); db.close(); process.exit(0); });
