// Lecture et écriture de fichiers Excel (.xlsx), sans dépendance.
'use strict';
const zlib = require('node:zlib');

/* ---------- dates : Excel et Google Sheets stockent l'heure affichée, sans fuseau ---------- */
const FUSEAU = 'Europe/Paris';
const fmt = new Intl.DateTimeFormat('en-GB', { timeZone: FUSEAU, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' });
function decalage(ms) {   // écart Paris - UTC, en ms, à cet instant
  const p = Object.fromEntries(fmt.formatToParts(new Date(ms)).map(x => [x.type, +x.value]));
  return Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second) - Math.floor(ms / 1000) * 1000;
}
function parisVersMs(mural) { const a = mural - decalage(mural); return mural - decalage(a); }
const serieVersMs = n => parisVersMs(Math.round((n - 25569) * 86400) * 1000);
const msVersSerie = ms => (ms + decalage(ms)) / 86400000 + 25569;

/* ---------- lecture ---------- */
function dezip(buf) {
  let e = buf.length - 22;
  while (e >= 0 && buf.readUInt32LE(e) !== 0x06054b50) e--;
  if (e < 0) throw new Error('Ce fichier n’est pas un fichier Excel (.xlsx).');
  const out = new Map();
  let p = buf.readUInt32LE(e + 16), total = 0;
  for (let n = buf.readUInt16LE(e + 10); n > 0; n--) {
    if (buf.readUInt32LE(p) !== 0x02014b50) throw new Error('Fichier Excel abîmé.');
    const methode = buf.readUInt16LE(p + 10), taille = buf.readUInt32LE(p + 20);
    const ln = buf.readUInt16LE(p + 28), lx = buf.readUInt16LE(p + 30), lc = buf.readUInt16LE(p + 32), local = buf.readUInt32LE(p + 42);
    const nom = buf.toString('utf8', p + 46, p + 46 + ln);
    const debut = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    if (/\.(xml|rels)$/.test(nom)) {
      const brut = buf.subarray(debut, debut + taille);
      const d = methode === 0 ? brut : zlib.inflateRawSync(brut, { maxOutputLength: 40e6 });
      total += d.length;
      if (total > 80e6) throw new Error('Fichier Excel trop gros.');
      out.set(nom, d.toString('utf8'));
    }
    p += 46 + ln + lx + lc;
  }
  return out;
}
const deXml = s => s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (m, x) => {
  if (x[0] === '#') return String.fromCodePoint(x[1].toLowerCase() === 'x' ? parseInt(x.slice(2), 16) : +x.slice(1));
  return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[x.toLowerCase()];
});
const attr = (s, n) => { const m = new RegExp('(?:^|\\s)' + n + '="([^"]*)"').exec(s); return m ? deXml(m[1]) : ''; };
const textes = s => [...s.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => deXml(m[1])).join('');
const colonne = ref => { let n = 0; for (const c of ref.replace(/\d+/g, '')) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };

/** Renvoie { 'Nom onglet': [[valeurs de la ligne 1], …] } ; case vide = ''. */
function lire(buf) {
  const z = dezip(buf);
  const wb = z.get('xl/workbook.xml');
  if (!wb) throw new Error('Ce fichier n’est pas un fichier Excel (.xlsx).');
  const liens = {};
  for (const m of (z.get('xl/_rels/workbook.xml.rels') || '').matchAll(/<Relationship\s([^>]*?)\/?>/g)) liens[attr(m[1], 'Id')] = attr(m[1], 'Target');
  const partage = [...(z.get('xl/sharedStrings.xml') || '').matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => textes(m[1] || ''));
  const res = {};
  for (const m of wb.matchAll(/<sheet\s([^>]*?)\/?>/g)) {
    const cible = (liens[attr(m[1], 'r:id')] || '').replace(/^\//, '');
    const xml = z.get(cible.startsWith('xl/') ? cible : 'xl/' + cible) || '';
    const lignes = [];
    for (const r of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const no = (+attr(r[1], 'r') || lignes.length + 1) - 1, l = [];
      if (no > 20000) break;
      for (const c of (r[2] || '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = attr(c[1], 'r'), i = ref ? colonne(ref) : l.length, t = attr(c[1], 't'), dans = c[2] || '';
        if (i > 500) continue;
        const v = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(dans);
        l[i] = t === 'inlineStr' ? textes(dans) : !v ? '' : t === 's' ? partage[+v[1]] ?? '' : t === 'b' ? v[1] === '1' : t === 'str' || t === 'e' || t === 'd' ? deXml(v[1]) : +v[1];
      }
      lignes[no] = Array.from(l, x => x ?? '');
    }
    res[attr(m[1], 'name')] = Array.from(lignes, x => x || []);
  }
  return res;
}

/* ---------- écriture ---------- */
const xml = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const lettre = i => { let s = ''; for (i++; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
function zip(fichiers) {
  const corps = [], table = []; let pos = 0;
  for (const [nom, txt] of fichiers) {
    const n = Buffer.from(nom), d = Buffer.from(txt), c = zlib.deflateRawSync(d), h = Buffer.alloc(30), t = Buffer.alloc(46), crc = zlib.crc32(d);
    h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(0x0800, 6); h.writeUInt16LE(8, 8); h.writeUInt16LE(0x21, 12);
    h.writeUInt32LE(crc, 14); h.writeUInt32LE(c.length, 18); h.writeUInt32LE(d.length, 22); h.writeUInt16LE(n.length, 26);
    t.writeUInt32LE(0x02014b50, 0); t.writeUInt16LE(20, 4); h.copy(t, 6, 4, 30); t.writeUInt32LE(pos, 42);
    corps.push(h, n, c); table.push(t, n); pos += 30 + n.length + c.length;
  }
  const dir = Buffer.concat(table), f = Buffer.alloc(22);
  f.writeUInt32LE(0x06054b50, 0); f.writeUInt16LE(fichiers.length, 8); f.writeUInt16LE(fichiers.length, 10); f.writeUInt32LE(dir.length, 12); f.writeUInt32LE(pos, 16);
  return Buffer.concat([...corps, dir, f]);
}
/** onglets : [{ nom, lignes: [[…]], largeurs: [] }] ; une date s'écrit { ms } ou { ms, jour: true }. */
function ecrire(onglets) {
  const T = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006/';
  const cel = (v, i, r) => {
    const ref = lettre(i) + (r + 1);
    if (v === '' || v === null || v === undefined) return '';
    if (typeof v === 'object') return `<c r="${ref}" s="${v.jour ? 3 : 2}"><v>${msVersSerie(v.ms)}</v></c>`;
    if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
    return `<c r="${ref}" s="${r ? 4 : 1}" t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
  };
  const f = [
    ['[Content_Types].xml', T + `<Types xmlns="${P}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${onglets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
    ['_rels/.rels', T + `<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', T + `<workbook xmlns="${M}" xmlns:r="${R}"><sheets>${onglets.map((o, i) => `<sheet name="${xml(o.nom.replace(/[[\]:*?/\\]/g, '-').slice(0, 31))}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', T + `<Relationships xmlns="${P}relationships">${onglets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${onglets.length + 1}" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', T + `<styleSheet xmlns="${M}"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy\\ hh:mm"/><numFmt numFmtId="165" formatCode="dd/mm/yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F5F8B"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf xfId="0"/><xf xfId="0" fontId="1" fillId="2" applyFont="1" applyFill="1"/><xf xfId="0" numFmtId="164" applyNumberFormat="1"/><xf xfId="0" numFmtId="165" applyNumberFormat="1"/><xf xfId="0" numFmtId="49" applyNumberFormat="1"/></cellXfs></styleSheet>`],
    ...onglets.map((o, i) => [`xl/worksheets/sheet${i + 1}.xml`, T + `<worksheet xmlns="${M}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${(o.lignes[0] || ['']).map((_, k) => `<col min="${k + 1}" max="${k + 1}" width="${(o.largeurs || [])[k] || 18}" customWidth="1"/>`).join('')}</cols><sheetData>${o.lignes.map((l, r) => `<row r="${r + 1}">${l.map((v, k) => cel(v, k, r)).join('')}</row>`).join('')}</sheetData></worksheet>`])
  ];
  return zip(f);
}
module.exports = { lire, ecrire, serieVersMs, parisVersMs };
