/**
 * Demandes de modification d'horaire.
 * A coller dans Extensions > Apps Script d'une feuille Google, puis Deployer > Nouveau deploiement > Application Web
 * (Executer en tant que : moi ; Qui a acces : tout le monde).
 * La premiere fois que l'espace gerant lit les demandes, sa cle (empreinte) est retenue : ensuite, lui seul peut les lire et les valider.
 */
const ONGLET = 'Demandes';
const ENTETES = ['id', 're\u00e7ue le', 'who', 'employ\u00e9', 'jour', 'pr\u00e9vu', 'demand\u00e9', 'commentaire', 'statut', 'd\u00e9cid\u00e9e le', 'type', 'motif', 'fin'];
/* Calendrier des conges : une ligne par conge accepte. Tu peux aussi ajouter, corriger ou effacer des lignes a la main. */
const ONGLET_CONGES = 'Cong\u00e9s';
const ENTETES_CONGES = ['Employ\u00e9', 'Du', 'Au', 'Note', 'Demande (ne pas modifier)', 'Semaine (auto)', 'Type'];
/* Types : 'Cong\u00e9 pay\u00e9' (vide = conge paye), 'Repos', 'Repos matin', 'Repos apr\u00e8s-midi' */
const estRepos_ = t => /^repos/i.test(String(t || ''));
const typeCourt_ = t => !estRepos_(t) ? '' : /matin/i.test(t) ? ' (repos matin)' : /apr/i.test(t) ? ' (repos apr\u00e8s-midi)' : ' (repos)';

function feuille_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(ONGLET);
  if (!s) { s = ss.insertSheet(ONGLET); s.appendRow(ENTETES); s.setFrozenRows(1); }
  if (s.getRange(1, ENTETES.length).getValue() !== ENTETES[ENTETES.length - 1]) s.getRange(1, ENTETES.length).setValue(ENTETES[ENTETES.length - 1]);
  return s;
}
function feuilleConges_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let c = ss.getSheetByName(ONGLET_CONGES);
  if (!c) {
    c = ss.insertSheet(ONGLET_CONGES); c.appendRow(ENTETES_CONGES); c.setFrozenRows(1);
    c.getRange('B:C').setNumberFormat('dd/mm/yyyy'); c.setColumnWidth(1, 200); c.setColumnWidth(4, 260);
  }
  return c;
}
/* Date d'une cellule (date, 'aaaa-mm-jj' ou 'jj/mm/aaaa') -> 'aaaa-mm-jj' */
function iso_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Europe/Brussels', 'yyyy-MM-dd');
  const t = String(v || '').replace(/^'/, '').trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}
const date_ = iso => { const p = iso.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2], 12); };
/* Le calendrier suit les demandes de conge acceptees : ajoute celles qui manquent, retire celles qui ne sont plus acceptees */
function syncConges_(rows) {
  const c = feuilleConges_();
  const n = c.getLastRow() - 1;
  const cur = n > 0 ? c.getRange(2, 1, n, ENTETES_CONGES.length).getValues() : [];
  const ok = {};
  rows.forEach(r => { if (r[10] === 'cong\u00e9' && r[8] === 'accept\u00e9e') ok[r[0]] = r; });
  for (let i = cur.length - 1; i >= 0; i--) { const id = cur[i][4]; if (id && !ok[id]) c.deleteRow(i + 2); }
  const have = {}; cur.forEach(r => { if (r[4]) have[r[4]] = 1; });
  Object.keys(ok).forEach(id => {
    if (have[id]) return;
    const r = ok[id], from = iso_(r[4]), to = iso_(r[12]) || from;
    if (!from) return;
    c.appendRow([String(r[3]).replace(/^'/, ''), date_(from), date_(to < from ? from : to), String(r[7] || '').replace(/^'/, ''), id, '', 'Cong\u00e9 pay\u00e9']);
  });
  for (let h = 6; h <= ENTETES_CONGES.length; h++) if (c.getRange(1, h).getValue() !== ENTETES_CONGES[h - 1]) c.getRange(1, h).setValue(ENTETES_CONGES[h - 1]);
  const m = c.getLastRow() - 1;
  if (m < 1) { calSur_(); return; }
  c.getRange(2, 1, m, ENTETES_CONGES.length).sort([{ column: 2, ascending: true }, { column: 1, ascending: true }]);
  /* Range la feuille par semaine : numero de semaine en colonne F, et une couleur de fond qui alterne a chaque semaine */
  /* Repos en bleu (colonne Type), conges payes sur fond vert/blanc qui alterne par semaine */
  const all = c.getRange(2, 1, m, 7).getValues();
  const lab = [], bg = [], ty = [];
  let prev = '', band = false;
  all.forEach(r => {
    const iso = iso_(r[1]);
    const w = iso ? semaine_(iso) : '';
    if (w !== prev) { band = !band; prev = w; }
    lab.push([w]);
    ty.push([r[6] || 'Cong\u00e9 pay\u00e9']);
    const col = band ? '#eaf5ee' : '#ffffff';
    const row = [col, col, col, col, col, col, estRepos_(r[6]) ? '#d6e6ff' : '#ffe3c2'];
    if (estRepos_(r[6])) row[0] = '#d6e6ff';
    bg.push(row);
  });
  c.getRange(2, 6, m, 1).setValues(lab);
  c.getRange(2, 7, m, 1).setValues(ty);
  c.getRange(2, 1, m, 7).setBackgrounds(bg);
  calSur_();
}
/* Le calendrier ne doit jamais bloquer les demandes : en cas d'erreur, on la note dans la cellule A1 */
function calSur_() {
  try { calendrier_(); } catch (err) {
    try { const k = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ONGLET_CAL); if (k) k.getRange(1, 1).setValue('Erreur du calendrier : ' + err); } catch (e2) {}
  }
}
/* ---------- Onglet "Regles" : regles des conges, modifiables a la main ---------- */
const ONGLET_REGLES = 'R\u00e8gles';
function feuilleRegles_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let r = ss.getSheetByName(ONGLET_REGLES);
  if (!r) r = ss.insertSheet(ONGLET_REGLES);
  if (r.getRange(1, 4).getValue() !== 'v2') {
    /* Mise en place (ou mise a jour) de l'onglet ; on garde les valeurs deja saisies en colonne B */
    const old = r.getLastRow() >= 4 ? r.getRange(2, 2, 3, 1).getValues() : [[7], [14], ['12']];
    r.clear(); r.clearFormats();
    r.getRange(1, 1, 5, 2).setValues([
      ['R\u00e8gles des cong\u00e9s (modifie les valeurs de la colonne B)', ''],
      ['D\u00e9lai minimum avant le cong\u00e9 (jours)', old[0][0] === '' ? 7 : old[0][0]],
      ['Dur\u00e9e maximum d\u2019affil\u00e9e (jours)', old[1][0] === '' ? 14 : old[1][0]],
      ['Mois interdits (num\u00e9ros s\u00e9par\u00e9s par des virgules, 12 = d\u00e9cembre)', String(old[2][0] === '' ? '12' : old[2][0])],
      ['Maximum de personnes en cong\u00e9 le m\u00eame jour', 2]]);
    r.getRange(1, 4).setValue('v2').setFontColor('#ffffff');
    r.getRange(7, 1).setValue('Groupes : deux personnes d\u2019un m\u00eame groupe ne peuvent pas \u00eatre en cong\u00e9 en m\u00eame temps. Un groupe par ligne, un nom par case (le pr\u00e9nom suffit s\u2019il est unique).');
    r.getRange(8, 1, 5, 3).setValues([
      ['CELANT Marie', 'CELANT Thomas', 'MATHIEU Perrine'],
      ['CELANT Marie', 'BOEGEN Estelle', 'VAN RANSBEEK Wendy'],
      ['CELANT Marie', 'BARDIAUX Romane', ''],
      ['BARDIAUX Romane', 'MATHIEU Perrine', ''],
      ['BECHET Fanny', 'LECLERCQ Thomas', '']]);
    r.getRange('A1').setFontWeight('bold').setFontSize(12); r.getRange('A7:F7').merge().setFontWeight('bold').setBackground('#e6f3ec').setWrap(true);
    r.setRowHeight(7, 42); r.setColumnWidth(1, 330); for (let c = 2; c <= 6; c++) r.setColumnWidth(c, 180); r.getRange('B4').setNumberFormat('@');
  }
  const v = r.getRange(2, 2, 4, 1).getValues();
  const n = Math.max(0, r.getLastRow() - 7);
  const groupes = (n ? r.getRange(8, 1, n, 6).getValues() : []).map(x => x.map(y => String(y || '').trim()).filter(Boolean)).filter(g => g.length > 1);
  return {
    delai: Number(v[0][0]) || 0, duree: Number(v[1][0]) || 0,
    mois: String(v[2][0] || '').split(/[^0-9]+/).map(Number).filter(m => m >= 1 && m <= 12),
    max: Number(v[3][0]) || 0, groupes
  };
}
/* Nom compare sans accents ni ordre des mots ; "Fanny" correspond a "BECHET Fanny" */
const mots_ = n => String(n || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().split(/[^A-Z0-9']+/).filter(Boolean);
const meme_ = (court, long) => { const a = mots_(court), b = mots_(long); return a.length > 0 && a.every(w => b.indexOf(w) >= 0); };
/* Verifie une demande de conge ; renvoie la regle enfreinte (pour la feuille), ou '' */
function regleConge_(nom, from, to, rows) {
  const R = feuilleRegles_();
  const tz = 'Europe/Brussels', auj = date_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'));
  const a = date_(from), b = date_(to);
  const jours = Math.round((b - a) / 864e5) + 1;
  if (R.delai && Math.round((a - auj) / 864e5) < R.delai) return 'd\u00e9lai < ' + R.delai + ' j';
  if (R.duree && jours > R.duree) return 'dur\u00e9e > ' + R.duree + ' j';
  for (let d = new Date(a); d <= b; d.setDate(d.getDate() + 1)) if (R.mois.indexOf(d.getMonth() + 1) >= 0) return 'mois interdit';
  const autres = [];
  R.groupes.forEach(g => { if (g.some(x => meme_(x, nom))) g.forEach(x => { if (!meme_(x, nom)) autres.push(x); }); });
  if (autres.length || R.max) {
    const c = feuilleConges_(), n = c.getLastRow() - 1;
    const pris = (n > 0 ? c.getRange(2, 1, n, 7).getValues() : []).filter(r => !estRepos_(r[6])).map(r => ({ name: String(r[0]).trim(), from: iso_(r[1]), to: iso_(r[2]) || iso_(r[1]) }));
    rows.filter(r => r[10] === 'cong\u00e9' && r[8] === 'attente').forEach(r => pris.push({ name: String(r[3]).replace(/^'/, ''), from: iso_(r[4]), to: iso_(r[12]) || iso_(r[4]) }));
    const chev = pris.filter(p => p.from && p.from <= to && p.to >= from && !meme_(nom, p.name));
    const x = chev.find(p => autres.some(o => meme_(o, p.name)));
    if (x) return 'conflit avec ' + x.name;
    if (R.max) {
      for (let d = new Date(a); d <= b; d.setDate(d.getDate() + 1)) {
        const iso = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
        const qui = {}; chev.forEach(p => { if (p.from <= iso && iso <= p.to) qui[mots_(p.name).sort().join(' ')] = 1; });
        if (Object.keys(qui).length + 1 > R.max) return 'plus de ' + R.max + ' personnes en cong\u00e9 le ' + Utilities.formatDate(d, tz, 'dd/MM');
      }
    }
  }
  return '';
}

/* ---------- Onglet "Calendrier" : vue lisible, une ligne par semaine, une colonne par jour ----------
   Il est refait automatiquement : ne pas le modifier a la main (modifier l'onglet "Conges"). */
const ONGLET_CAL = 'Calendrier';
function calendrier_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const c = feuilleConges_(), n = c.getLastRow() - 1;
  const items = (n > 0 ? c.getRange(2, 1, n, 7).getValues() : [])
    .map(r => ({ name: String(r[0] || '').trim(), from: iso_(r[1]), to: iso_(r[2]) || iso_(r[1]), type: r[6] }))
    .filter(x => x.name && x.from);
  let k = ss.getSheetByName(ONGLET_CAL);
  if (!k) { k = ss.insertSheet(ONGLET_CAL, 0); }
  k.setFrozenRows(0); k.setFrozenColumns(0);
  k.getRange(1, 1, Math.max(k.getMaxRows(), 1), Math.max(k.getMaxColumns(), 8)).breakApart();
  k.clear(); k.clearFormats();
  const JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche'];
  const tz = 'Europe/Brussels', f = (d, p) => Utilities.formatDate(d, tz, p);
  const auj = date_(f(new Date(), 'yyyy-MM-dd'));
  const lun0 = new Date(auj); lun0.setDate(auj.getDate() - (auj.getDay() + 6) % 7 - 14);
  let fin = new Date(lun0); fin.setDate(fin.getDate() + 7 * 28);
  items.forEach(x => { const t = date_(x.to); if (t > fin) fin = t; });
  const semaines = [];
  for (let l = new Date(lun0); l <= fin; l.setDate(l.getDate() + 7)) semaines.push(new Date(l));

  k.getRange(1, 1).setValue('Calendrier des cong\u00e9s  \u2022  mis \u00e0 jour le ' + f(new Date(), 'dd/MM/yyyy HH:mm') + '  \u2022  pour modifier, utilise l\u2019onglet \u00ab Cong\u00e9s \u00bb')
    .setFontSize(10).setFontColor('#5f6b66').setFontStyle('italic');
  k.getRange(2, 1, 1, 8).setValues([['Semaine'].concat(JOURS)])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#0a7a3e').setHorizontalAlignment('center').setVerticalAlignment('middle');
  k.setRowHeight(2, 30);
  const rich = [], bg = [];
  const gris = SpreadsheetApp.newTextStyle().setForegroundColor('#8a9590').setFontSize(9).build();
  const nom = SpreadsheetApp.newTextStyle().setForegroundColor('#1b2420').setBold(true).setFontSize(10).build();
  const sem = SpreadsheetApp.newTextStyle().setForegroundColor('#0a5c2f').setBold(true).setFontSize(11).build();
  const semG = SpreadsheetApp.newTextStyle().setForegroundColor('#8a9590').setFontSize(9).build();
  semaines.forEach((l, i) => {
    const dim = new Date(l); dim.setDate(l.getDate() + 6);
    const lab = semaine_(f(l, 'yyyy-MM-dd')).replace(/ \(.*$/, '').replace('Semaine ', 'S'), dates = f(l, 'dd/MM') + ' \u2013 ' + f(dim, 'dd/MM');
    const t0 = lab + '\n' + dates;
    const row = [SpreadsheetApp.newRichTextValue().setText(t0).setTextStyle(0, lab.length, sem).setTextStyle(lab.length + 1, t0.length, semG).build()];
    const cur = l <= auj && auj <= dim;
    const rb = [cur ? '#cdebd8' : (i % 2 ? '#f3f6f4' : '#ffffff')];
    for (let j = 0; j < 7; j++) {
      const d = new Date(l); d.setDate(l.getDate() + j);
      const iso = f(d, 'yyyy-MM-dd');
      const ql = items.filter(x => x.from <= iso && iso <= x.to);
      const qui = ql.map(x => x.name + typeCourt_(x.type));
      const head = f(d, 'd') + (d.getDate() === 1 || j === 0 && i === 0 ? ' ' + ['janv.', 'f\u00e9vr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'ao\u00fbt', 'sept.', 'oct.', 'nov.', 'd\u00e9c.'][d.getMonth()] : '');
      const txt = qui.length ? head + '\n' + qui.join('\n') : head;
      let rt = SpreadsheetApp.newRichTextValue().setText(txt).setTextStyle(0, head.length, gris);
      if (qui.length) rt = rt.setTextStyle(head.length + 1, txt.length, nom);
      row.push(rt.build());
      const today = iso === f(auj, 'yyyy-MM-dd');
      rb.push(qui.length ? (ql.every(x => estRepos_(x.type)) ? '#d6e6ff' : '#ffe3c2') : today ? '#cdebd8' : j > 4 ? '#eceff0' : (cur ? '#eef8f1' : (i % 2 ? '#f9fbfa' : '#ffffff')));
    }
    rich.push(row); bg.push(rb);
  });
  const r = k.getRange(3, 1, semaines.length, 8);
  r.setRichTextValues(rich).setBackgrounds(bg).setVerticalAlignment('top').setWrap(true)
    .setBorder(true, true, true, true, true, true, '#d5ddd9', SpreadsheetApp.BorderStyle.SOLID);
  k.getRange(3, 1, semaines.length, 1).setVerticalAlignment('middle').setHorizontalAlignment('center');
  k.setColumnWidth(1, 96); for (let j = 2; j <= 8; j++) k.setColumnWidth(j, j > 6 ? 110 : 140);
  for (let i = 0; i < semaines.length; i++) k.setRowHeight(3 + i, 54);
  k.setFrozenRows(2); k.setFrozenColumns(1); k.setHiddenGridlines(true);
}
/* Quand tu modifies l'onglet "Conges" a la main, le calendrier se refait tout seul */
function onEdit(e) {
  try { if (e && e.range && e.range.getSheet().getName() === ONGLET_CONGES) calSur_(); } catch (err) {}
}

/* 'Semaine 53 (28/12 - 03/01)' : semaine ISO, du lundi au dimanche */
function semaine_(iso) {
  const d = date_(iso), lun = new Date(d); lun.setDate(d.getDate() - (d.getDay() + 6) % 7);
  const dim = new Date(lun); dim.setDate(lun.getDate() + 6);
  const t = new Date(lun); t.setDate(lun.getDate() + 3);
  const j1 = new Date(t.getFullYear(), 0, 4);
  const n = 1 + Math.round(((t - j1) / 864e5 - 3 + (j1.getDay() + 6) % 7) / 7);
  const f = x => Utilities.formatDate(x, 'Europe/Brussels', 'dd/MM');
  return 'Semaine ' + n + ' (' + f(lun) + ' - ' + f(dim) + ')';
}
/* ---------- Notes partagees entre collegues d'un meme groupe (onglet "Notes", effacees apres 7 jours) ---------- */
const ONGLET_NOTES = 'Notes';
const ENTETES_NOTES = ['id', 'post\u00e9e le', 'de', 'pour', 'note', 'lu par'];
const ONESIGNAL_APP = 'd378de31-629f-4eee-bc17-9c5204968404';
const SITE = 'https://tcelant.github.io/horaires/';
function feuilleNotes_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let n = ss.getSheetByName(ONGLET_NOTES);
  if (!n) { n = ss.insertSheet(ONGLET_NOTES); n.appendRow(ENTETES_NOTES); n.setFrozenRows(1); n.setColumnWidth(5, 380); }
  return n;
}
/* Groupes des notes (onglet "Groupes notes", independant des groupes de conges) */
const ONGLET_GN = 'Groupes notes';
function groupesNotes_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let g = ss.getSheetByName(ONGLET_GN);
  if (!g) {
    g = ss.insertSheet(ONGLET_GN);
    g.getRange(1, 1, 1, 2).setValues([['Groupe', 'Membres (un nom par case, vers la droite)']]).setFontWeight('bold');
    g.setFrozenRows(1); g.setColumnWidth(1, 180);
    const v = [['Responsables', 'CELANT Marie', 'MATHIEU Perrine', 'CELANT Thomas'],
      ['F&L et cr\u00e8merie', 'BECHET Fanny', 'LECLERCQ Thomas', 'CELANT Thomas'],
      ['Traiteur', 'CELANT Marie', 'BOEGEN Estelle', ''],
      ['Charcuterie', 'CELANT Marie', 'MATHIEU Perrine', 'BARDIAUX Romane']];
    g.getRange(2, 1, v.length, 4).setValues(v);
  }
  const n = g.getLastRow() - 1;
  return (n > 0 ? g.getRange(2, 1, n, Math.max(2, g.getLastColumn())).getValues() : [])
    .map(r => ({ nom: String(r[0]).trim(), membres: r.slice(1).map(x => String(x).trim()).filter(Boolean) }))
    .filter(x => x.nom && x.membres.length);
}
const estMoi_ = (a, b) => meme_(a, b) && meme_(b, a);
/* Groupes dont on fait partie, et collegues de ces groupes */
function contactsDe_(nom) {
  const gs = groupesNotes_().filter(g => g.membres.some(x => estMoi_(x, nom)));
  const vus = {}, gens = [];
  gs.forEach(g => g.membres.forEach(x => { const k = mots_(x).sort().join(' '); if (!estMoi_(x, nom) && !vus[k]) { vus[k] = 1; gens.push(x); } }));
  return { groupes: gs, gens };
}
const PREFIXE_G = 'Groupe : ';
/* Destinataires d'une note : les membres du groupe (sauf l'auteur), ou la personne */
function destinataires_(pour, de, gs) {
  if (String(pour).indexOf(PREFIXE_G) === 0) {
    const g = (gs || groupesNotes_()).find(x => x.nom === String(pour).slice(PREFIXE_G.length));
    return g ? g.membres.filter(x => !estMoi_(x, de)) : [];
  }
  return [String(pour)];
}
/* Colonne "lu par" : "NOM=date;NOM=date" (ancien format : une date seule = lu par le destinataire) */
function lecteurs_(v, pour) {
  const t = String(v || '').replace(/^'/, '').trim(); if (!t) return [];
  if (t.indexOf('=') < 0) return [{ name: String(pour), at: t }];
  return t.split(';').filter(Boolean).map(x => { const i = x.lastIndexOf('='); return { name: x.slice(0, i), at: x.slice(i + 1) }; });
}
function notesLignes_(sh) {
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, ENTETES_NOTES.length).getValues() : [];
  const limite = Date.now() - 7 * 864e5;
  for (let i = rows.length - 1; i >= 0; i--) {
    const t = new Date(String(rows[i][1]).replace(/^'/, '')).getTime();
    if (!rows[i][0] || !(t > limite)) { sh.deleteRow(i + 2); rows.splice(i, 1); }
  }
  return rows;
}
const cleNom_ = nom => 'nid:' + mots_(nom).sort().join(' ');
const prenom_ = nom => { const m = String(nom).trim().split(/\s+/); return m.length > 1 && m[0] === m[0].toUpperCase() ? m.slice(1).join(' ') : m[0]; };
/* Notification a une seule personne ; il faut la cle OneSignal dans les proprietes du script (ONESIGNAL_KEY) */
function pousse_(nom, titre, texte) {
  try {
    const props = PropertiesService.getScriptProperties();
    const key = props.getProperty('ONESIGNAL_KEY'), nid = props.getProperty(cleNom_(nom));
    if (!key || !nid) return;
    UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Key ' + key },
      payload: JSON.stringify({ app_id: ONESIGNAL_APP, target_channel: 'push', include_aliases: { external_id: [nid] },
        headings: { fr: titre, en: titre }, contents: { fr: texte, en: texte }, url: SITE + '#notes' })
    });
  } catch (e) {}
}
/* ---------- Compteur de conges payes (onglet "Droits") ----------
   Regles de decompte donnees par Thomas (decembre 2026), a ne pas perdre :
   - on compte l'annee civile ; seuls les conges payes comptent (pas les repos) ;
   - le dimanche ne compte jamais ; un samedi pose seul compte 1 jour ; mais une semaine complete
     compte 5 jours (pas 6 ni 7) : on decompte au plus 5 jours (ou la colonne C) par semaine ;
   - un jour ferie dans la periode ne compte pas en conge paye (il est compte en ferie) ;
   - certaines personnes (Wendy, Perrine, Thomas Celant) ont une semaine complete qui compte 4 jours :
     colonne "Jours par semaine complete" de l'onglet Droits ; on decompte alors au plus ce nombre
     de jours par semaine, moins les feries de cette semaine. */
const ONGLET_DROITS = 'Droits';
function feuilleDroits_(noms) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let d = ss.getSheetByName(ONGLET_DROITS);
  if (!d) {
    d = ss.insertSheet(ONGLET_DROITS);
    d.getRange(1, 1, 1, 3).setValues([['Employ\u00e9', 'Droit annuel (jours de cong\u00e9 pay\u00e9)', 'Jours par semaine compl\u00e8te']]).setFontWeight('bold');
    d.setFrozenRows(1); d.setColumnWidth(1, 200); d.setColumnWidth(2, 240); d.setColumnWidth(3, 200);
    d.getRange(1, 5).setValue('Une semaine compl\u00e8te compte 5 jours, ou le nombre de la colonne C (moins les f\u00e9ri\u00e9s). Un samedi seul compte 1 jour ; le dimanche et les jours f\u00e9ri\u00e9s ne comptent pas.');
  }
  const n = d.getLastRow() - 1;
  const rows = n > 0 ? d.getRange(2, 1, n, 3).getValues() : [];
  const ajout = [];
  /* Noms connus meme sans liste de l'espace gerant : groupes des regles, onglet Conges, demandes de conge */
  noms = (noms || []).slice();
  try { feuilleRegles_().groupes.forEach(g => g.forEach(x => noms.push(x))); } catch (e) {}
  try { const c = feuilleConges_(), m = c.getLastRow() - 1; if (m > 0) c.getRange(2, 1, m, 1).getValues().forEach(r => noms.push(String(r[0]).trim())); } catch (e) {}
  (noms || []).forEach(x => {
    if (!x || rows.some(r => meme_(r[0], x) && meme_(x, r[0])) || ajout.some(r => r[0] === x)) return;
    ajout.push([x, '', /WENDY|PERRINE|CELANT THOMAS|THOMAS CELANT/.test(mots_(x).join(' ')) ? 4 : 5]);
  });
  if (ajout.length) { d.getRange(d.getLastRow() + 1, 1, ajout.length, 3).setValues(ajout); rows.push.apply(rows, ajout); }
  return rows.filter(r => String(r[0]).trim()).map(r => ({ name: String(r[0]).trim(), droit: r[1] === '' ? null : Number(r[1]), semaine: Number(r[2]) || 5 }));
}
/* Annee du compteur : l'annee en cours, et deja l'annee suivante a partir de decembre (pas de conge en decembre) */
const anneeConges_ = () => { const d = new Date(); return d.getMonth() === 11 ? d.getFullYear() + 1 : d.getFullYear(); };
/* Jours feries belges de l'annee (fixes + Paques) */
function feries_(y) {
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const mois = Math.floor((h + l - 7 * m + 114) / 31), jour = ((h + l - 7 * m + 114) % 31) + 1;
  const paques = new Date(y, mois - 1, jour, 12), plus = k2 => { const x = new Date(paques); x.setDate(x.getDate() + k2); return x; };
  const z = n2 => String(n2).padStart(2, '0'), s = x => x.getFullYear() + '-' + z(x.getMonth() + 1) + '-' + z(x.getDate());
  return [y + '-01-01', s(plus(1)), y + '-05-01', s(plus(39)), s(plus(50)), y + '-07-21', y + '-08-15', y + '-11-01', y + '-11-11', y + '-12-25'];
}
/* Jours de conge paye decomptes pour une periode, limites a l'annee y */
function compteJours_(from, to, semaine, y) {
  const fer = {}; feries_(y).forEach(x => fer[x] = 1);
  const z = n2 => String(n2).padStart(2, '0'), s = x => x.getFullYear() + '-' + z(x.getMonth() + 1) + '-' + z(x.getDate());
  const debut = from < y + '-01-01' ? y + '-01-01' : from, fin = to > y + '-12-31' ? y + '-12-31' : to;
  if (debut > fin) return 0;
  const parSemaine = {};
  for (let d = date_(debut); s(d) <= fin; d.setDate(d.getDate() + 1)) {
    const wd = (d.getDay() + 6) % 7; if (wd > 5) continue;
    const lun = new Date(d); lun.setDate(lun.getDate() - wd); const k = s(lun);
    const w = parSemaine[k] || (parSemaine[k] = { ouvres: 0, feries: 0 });
    if (fer[s(d)]) w.feries++; else w.ouvres++;
  }
  let total = 0;
  Object.keys(parSemaine).forEach(k => { const w = parSemaine[k]; total += Math.min(w.ouvres, Math.max(0, semaine - w.feries)); });
  return total;
}
/* Solde d'une personne pour l'annee y : conges acceptes (onglet Conges) et demandes en attente */
function solde_(nom, droits, y, rows) {
  const dr = droits.find(r => meme_(r.name, nom) && meme_(nom, r.name)) || droits.find(r => meme_(r.name, nom));
  if (!dr || dr.droit == null || isNaN(dr.droit)) return null;
  const c = feuilleConges_(), n = c.getLastRow() - 1;
  let pris = 0, attente = 0;
  (n > 0 ? c.getRange(2, 1, n, 7).getValues() : []).filter(r => !estRepos_(r[6]) && String(r[0]).trim() && meme_(nom, String(r[0])) && meme_(String(r[0]), nom))
    .forEach(r => { pris += compteJours_(iso_(r[1]), iso_(r[2]) || iso_(r[1]), dr.semaine, y); });
  (rows || []).filter(r => r[10] === 'cong\u00e9' && r[8] === 'attente' && meme_(nom, String(r[3]).replace(/^'/, '')))
    .forEach(r => { attente += compteJours_(iso_(r[4]), iso_(r[12]) || iso_(r[4]), dr.semaine, y); });
  return { annee: y, droit: dr.droit, pris, attente, reste: dr.droit - pris, semaine: dr.semaine };
}
function reponse_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const txt_ = (v, n) => "'" + String(v == null ? '' : v).slice(0, n || 300); // apostrophe = texte tel quel dans la feuille

function doGet() { return reponse_({ ok: true, service: 'demandes-horaire' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    const s = feuille_();
    const props = PropertiesService.getScriptProperties();
    const gerant = () => {
      if (!b.key || String(b.key).length < 32) return false;
      const k = props.getProperty('CLE_GERANT');
      if (!k) { props.setProperty('CLE_GERANT', b.key); return true; }
      return k === b.key;
    };
    const lignes = () => s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, ENTETES.length).getValues() : [];
    const vers = r => ({ id: r[0], at: String(r[1]), name: r[3], day: String(r[4]), old: r[5], asked: r[6], comment: r[7], status: r[8], decided: String(r[9]), type: r[10] || 'modification', auto: r[11] === 'auto', rule: /^'?r\u00e8gle/.test(String(r[11])) ? String(r[11]).replace(/^'/, '') : '' });

    if (b.action === 'submit') {
      if (!b.who || !b.name || !/^\d{4}-\d{2}-\d{2}$/.test(b.day || '')) return reponse_({ ok: false, error: 'incomplet' });
      const mine = lignes().filter(r => r[2] === b.who && r[8] === 'attente');
      if (mine.length >= 20) return reponse_({ ok: false, error: 'trop' });
      const id = Utilities.getUuid();
      const conge = b.type === 'cong\u00e9';
      if (conge) {
        const fin = /^\d{4}-\d{2}-\d{2}$/.test(b.end || '') && b.end >= b.day ? b.end : b.day;
        const regle = regleConge_(String(b.name), b.day, fin, lignes());
        if (regle) {
          /* Gardee dans la feuille pour le gerant, refusee automatiquement ; l'employe voit seulement un message general */
          const now0 = txt_(new Date().toISOString());
          s.appendRow([id, now0, txt_(b.who, 80), txt_(b.name, 80), txt_(b.day, 10), '', txt_(b.asked), txt_(b.comment, 500), 'refus\u00e9e', now0, 'cong\u00e9', txt_('r\u00e8gle : ' + regle, 120), txt_(fin, 10)]);
          return reponse_({ ok: false, error: 'regle' });
        }
      }
      // Regle du gerant : une modification qui ajoute moins de 30 minutes est refusee automatiquement
      const plus = Number(b.newMin) - Number(b.oldMin);
      const auto = !conge && isFinite(plus) && plus > 0 && plus < 30;
      const now = txt_(new Date().toISOString());
      s.appendRow([id, now, txt_(b.who, 80), txt_(b.name, 80), txt_(b.day, 10), txt_(b.old), txt_(b.asked), txt_(b.comment, 500),
        auto ? 'refus\u00e9e' : 'attente', auto ? now : '', conge ? 'cong\u00e9' : 'modification', auto ? 'auto' : '',
        conge && /^\d{4}-\d{2}-\d{2}$/.test(b.end || '') ? txt_(b.end, 10) : '']);
      return reponse_({ ok: true, id, status: auto ? 'refus\u00e9e' : 'attente' });
    }
    if (b.action === 'mine') {
      if (!b.who) return reponse_({ ok: false });
      return reponse_({ ok: true, items: lignes().filter(r => r[2] === b.who).map(vers) });
    }
    if (b.action === 'pris') {
      /* Pour le petit calendrier de l'employe : ses conges, et les jours deja pris (sans dire par qui) */
      if (!b.who || !b.name) return reponse_({ ok: false });
      const nom = String(b.name), rows = lignes(), R = feuilleRegles_();
      const c = feuilleConges_(), n = c.getLastRow() - 1;
      const tous = (n > 0 ? c.getRange(2, 1, n, 7).getValues() : []).filter(r => !estRepos_(r[6]))
        .map(r => ({ name: String(r[0]).trim(), from: iso_(r[1]), to: iso_(r[2]) || iso_(r[1]), st: 'accept\u00e9e' }));
      rows.filter(r => r[10] === 'cong\u00e9' && r[8] === 'attente')
        .forEach(r => tous.push({ name: String(r[3]).replace(/^'/, ''), from: iso_(r[4]), to: iso_(r[12]) || iso_(r[4]), st: 'attente' }));
      const autres = [];
      R.groupes.forEach(g => { if (g.some(x => meme_(x, nom))) g.forEach(x => { if (!meme_(x, nom)) autres.push(x); }); });
      const mine = tous.filter(p => p.from && meme_(nom, p.name)).map(p => ({ from: p.from, to: p.to, st: p.st }));
      const others = tous.filter(p => p.from && !meme_(nom, p.name));
      const tz = 'Europe/Brussels', bloques = [];
      const d = date_(Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')), fin = new Date(d); fin.setDate(fin.getDate() + 400);
      for (; d <= fin; d.setDate(d.getDate() + 1)) {
        const iso = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
        const ce = others.filter(p => p.from <= iso && iso <= p.to);
        if (!ce.length) continue;
        const qui = {}; ce.forEach(p => { qui[mots_(p.name).sort().join(' ')] = 1; });
        if (ce.some(p => autres.some(o => meme_(o, p.name))) || (R.max && Object.keys(qui).length + 1 > R.max)) bloques.push(iso);
      }
      let solde = null; try { solde = solde_(nom, feuilleDroits_(), anneeConges_(), rows); } catch (e3) {}
      return reponse_({ ok: true, mine, bloques, delai: R.delai, mois: R.mois, solde });
    }
    if (b.action === 'notes') {
      if (!b.who || !b.name) return reponse_({ ok: false });
      const nom = String(b.name);
      if (/^e[0-9a-f]{24}$/.test(String(b.nid || ''))) props.setProperty(cleNom_(nom), String(b.nid));
      const ct = contactsDe_(nom), gs = groupesNotes_(), rows = notesLignes_(feuilleNotes_());
      const notes = [];
      rows.forEach(r => {
        const de = String(r[2]).replace(/^'/, ''), pour = String(r[3]).replace(/^'/, '');
        const dest = destinataires_(pour, de, gs), lus = lecteurs_(r[5], pour);
        const mine = estMoi_(de, nom), pourMoi = dest.some(x => estMoi_(x, nom));
        if (!mine && !pourMoi) return;
        const moi = lus.find(l => estMoi_(l.name, nom));
        notes.push({ id: r[0], at: String(r[1]).replace(/^'/, ''), from: de, to: pour.replace(PREFIXE_G, ''), group: pour.indexOf(PREFIXE_G) === 0,
          text: String(r[4]).replace(/^'/, ''), mine, read: moi ? moi.at : '', readers: lus,
          pending: dest.filter(x => !lus.some(l => estMoi_(l.name, x))) });
      });
      return reponse_({ ok: true, groups: ct.groupes.map(g => ({ nom: g.nom, membres: g.membres.filter(x => !estMoi_(x, nom)) })), peers: ct.gens, notes });
    }
    if (b.action === 'note') {
      if (!b.who || !b.name || !b.to || !String(b.text || '').trim()) return reponse_({ ok: false });
      const nom = String(b.name), ct = contactsDe_(nom);
      let pour = '';
      if (b.group) { const g = ct.groupes.find(x => x.nom === String(b.to)); if (g) pour = PREFIXE_G + g.nom; }
      else pour = ct.gens.find(x => estMoi_(x, b.to)) || '';
      if (!pour) return reponse_({ ok: false, error: 'groupe' });
      const sh = feuilleNotes_(); notesLignes_(sh);
      const id = Utilities.getUuid(), texte = String(b.text).trim().slice(0, 500);
      sh.appendRow([id, txt_(new Date().toISOString()), txt_(nom, 80), txt_(pour, 120), txt_(texte, 500), '']);
      const titre = 'Note de ' + prenom_(nom) + (b.group ? ' (' + String(b.to) + ')' : '');
      destinataires_(pour, nom).forEach(x => pousse_(x, titre, texte.slice(0, 140)));
      return reponse_({ ok: true, id, to: pour.replace(PREFIXE_G, ''), pending: destinataires_(pour, nom) });
    }
    if (b.action === 'lu') {
      if (!b.who || !b.name || !b.id) return reponse_({ ok: false });
      const nom = String(b.name), sh = feuilleNotes_(), rows = notesLignes_(sh);
      const i = rows.findIndex(r => r[0] === b.id);
      if (i < 0) return reponse_({ ok: false });
      const de = String(rows[i][2]).replace(/^'/, ''), pour = String(rows[i][3]).replace(/^'/, '');
      const dest = destinataires_(pour, de), moi = dest.find(x => estMoi_(x, nom));
      if (!moi) return reponse_({ ok: false });
      const lus = lecteurs_(rows[i][5], pour);
      if (!lus.some(l => estMoi_(l.name, nom))) {
        lus.push({ name: moi, at: new Date().toISOString() });
        sh.getRange(i + 2, 6).setValue(txt_(lus.map(l => l.name + '=' + l.at).join(';'), 2000));
        pousse_(de, prenom_(nom) + ' a lu ta note', String(rows[i][4]).replace(/^'/, '').slice(0, 120));
      }
      return reponse_({ ok: true });
    }
    if (b.action === 'cancel') {
      const all = lignes();
      const i = all.findIndex(r => r[0] === b.id && r[2] === b.who && r[8] === 'attente');
      if (i < 0) return reponse_({ ok: false });
      s.getRange(i + 2, 9, 1, 2).setValues([['annul\u00e9e', txt_(new Date().toISOString())]]);
      return reponse_({ ok: true });
    }
    if (b.action === 'list') {
      if (!gerant()) return reponse_({ ok: false, error: 'cle' });
      return reponse_({ ok: true, items: lignes().map(vers) });
    }
    if (b.action === 'decide') {
      if (!gerant()) return reponse_({ ok: false, error: 'cle' });
      if (['accept\u00e9e', 'refus\u00e9e', 'attente'].indexOf(b.status) < 0) return reponse_({ ok: false });
      const all = lignes();
      const i = all.findIndex(r => r[0] === b.id);
      if (i < 0) return reponse_({ ok: false });
      s.getRange(i + 2, 9, 1, 2).setValues([[b.status, b.status === 'attente' ? '' : txt_(new Date().toISOString())]]);
      if (all[i][10] === 'cong\u00e9') { all[i][8] = b.status; syncConges_(all); }
      return reponse_({ ok: true });
    }
    if (b.action === 'conges') {
      if (!gerant()) return reponse_({ ok: false, error: 'cle' });
      syncConges_(lignes());
      const c = feuilleConges_(), n = c.getLastRow() - 1;
      const items = (n > 0 ? c.getRange(2, 1, n, ENTETES_CONGES.length).getValues() : [])
        .map(r => ({ name: String(r[0] || '').trim(), from: iso_(r[1]), to: iso_(r[2]) || iso_(r[1]), note: String(r[3] || ''), auto: !!r[4], type: String(r[6] || 'Cong\u00e9 pay\u00e9') }))
        .filter(x => x.name && x.from);
      let regles = null; try { regles = feuilleRegles_(); } catch (e2) {}
      let soldes = []; try {
        const y = anneeConges_(), droits = feuilleDroits_((b.noms || []).map(String)), rws = lignes();
        soldes = droits.map(d => ({ name: d.name, solde: solde_(d.name, droits, y, rws) }));
      } catch (e3) {}
      return reponse_({ ok: true, items, regles, soldes, url: SpreadsheetApp.getActiveSpreadsheet().getUrl() + '#gid=' + c.getSheetId() });
    }
    if (b.action === 'droit') {
      /* Le gerant saisit le droit annuel et la semaine (5 ou 4 jours) d'une personne */
      if (!gerant()) return reponse_({ ok: false, error: 'cle' });
      const nom = String(b.name || '').trim().slice(0, 80); if (!nom) return reponse_({ ok: false });
      feuilleDroits_([nom]);
      const d = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ONGLET_DROITS), n = d.getLastRow() - 1;
      const rows = n > 0 ? d.getRange(2, 1, n, 1).getValues() : [];
      const i = rows.findIndex(r => estMoi_(String(r[0]), nom));
      const droit = b.droit === '' || b.droit == null ? '' : Math.max(0, Math.min(60, Number(b.droit) || 0));
      if (i >= 0) {
        if (b.semaine == null) d.getRange(i + 2, 2).setValue(droit);
        else d.getRange(i + 2, 2, 1, 2).setValues([[droit, Number(b.semaine) === 4 ? 4 : 5]]);
      }
      return reponse_({ ok: true, solde: solde_(nom, feuilleDroits_(), anneeConges_(), lignes()) });
    }
    if (b.action === 'repos') {
      /* Repos ajoute par le gerant (demande faite de vive voix) : pas de verification des regles */
      if (!gerant()) return reponse_({ ok: false, error: 'cle' });
      const de = String(b.from || ''), a = String(b.to || b.from || '');
      if (!b.name || !/^\d{4}-\d{2}-\d{2}$/.test(de) || !/^\d{4}-\d{2}-\d{2}$/.test(a)) return reponse_({ ok: false, error: 'incomplet' });
      const type = b.part === 'cp' ? 'Cong\u00e9 pay\u00e9' : b.part === 'matin' ? 'Repos matin' : b.part === 'aprem' ? 'Repos apr\u00e8s-midi' : 'Repos';
      feuilleConges_().appendRow([String(b.name).slice(0, 80), date_(de), date_(a < de ? de : a), String(b.note || '').slice(0, 300), '', '', type]);
      syncConges_(lignes());
      return reponse_({ ok: true });
    }
    return reponse_({ ok: false, error: 'action' });
  } catch (err) {
    return reponse_({ ok: false, error: 'serveur', detail: String(err && err.message || err).slice(0, 200) });
  } finally {
    lock.releaseLock();
  }
}
