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
const ENTETES_CONGES = ['Employ\u00e9', 'Du', 'Au', 'Note', 'Demande (ne pas modifier)', 'Semaine (auto)'];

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
    c.appendRow([String(r[3]).replace(/^'/, ''), date_(from), date_(to < from ? from : to), String(r[7] || '').replace(/^'/, ''), id]);
  });
  if (c.getRange(1, 6).getValue() !== ENTETES_CONGES[5]) c.getRange(1, 6).setValue(ENTETES_CONGES[5]);
  const m = c.getLastRow() - 1;
  if (m < 1) return;
  c.getRange(2, 1, m, ENTETES_CONGES.length).sort([{ column: 2, ascending: true }, { column: 1, ascending: true }]);
  /* Range la feuille par semaine : numero de semaine en colonne F, et une couleur de fond qui alterne a chaque semaine */
  const du = c.getRange(2, 2, m, 1).getValues();
  const lab = [], bg = [];
  let prev = '', band = false;
  du.forEach(r => {
    const iso = iso_(r[0]);
    const w = iso ? semaine_(iso) : '';
    if (w !== prev) { band = !band; prev = w; }
    lab.push([w]);
    const col = band ? '#eaf5ee' : '#ffffff';
    bg.push([col, col, col, col, col, col]);
  });
  c.getRange(2, 6, m, 1).setValues(lab);
  c.getRange(2, 1, m, 6).setBackgrounds(bg);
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
    const vers = r => ({ id: r[0], at: String(r[1]), name: r[3], day: String(r[4]), old: r[5], asked: r[6], comment: r[7], status: r[8], decided: String(r[9]), type: r[10] || 'modification', auto: r[11] === 'auto' });

    if (b.action === 'submit') {
      if (!b.who || !b.name || !/^\d{4}-\d{2}-\d{2}$/.test(b.day || '')) return reponse_({ ok: false, error: 'incomplet' });
      const mine = lignes().filter(r => r[2] === b.who && r[8] === 'attente');
      if (mine.length >= 20) return reponse_({ ok: false, error: 'trop' });
      const id = Utilities.getUuid();
      const conge = b.type === 'cong\u00e9';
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
        .map(r => ({ name: String(r[0] || '').trim(), from: iso_(r[1]), to: iso_(r[2]) || iso_(r[1]), note: String(r[3] || ''), auto: !!r[4] }))
        .filter(x => x.name && x.from);
      return reponse_({ ok: true, items, url: SpreadsheetApp.getActiveSpreadsheet().getUrl() + '#gid=' + c.getSheetId() });
    }
    return reponse_({ ok: false, error: 'action' });
  } catch (err) {
    return reponse_({ ok: false, error: 'serveur' });
  } finally {
    lock.releaseLock();
  }
}
