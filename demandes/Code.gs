/**
 * Demandes de modification d'horaire.
 * A coller dans Extensions > Apps Script d'une feuille Google, puis Deployer > Nouveau deploiement > Application Web
 * (Executer en tant que : moi ; Qui a acces : tout le monde).
 * La premiere fois que l'espace gerant lit les demandes, sa cle (empreinte) est retenue : ensuite, lui seul peut les lire et les valider.
 */
const ONGLET = 'Demandes';
const ENTETES = ['id', 're\u00e7ue le', 'who', 'employ\u00e9', 'jour', 'pr\u00e9vu', 'demand\u00e9', 'commentaire', 'statut', 'd\u00e9cid\u00e9e le', 'type', 'motif'];

function feuille_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(ONGLET);
  if (!s) { s = ss.insertSheet(ONGLET); s.appendRow(ENTETES); s.setFrozenRows(1); }
  return s;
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
      // Regle du gerant : une modification qui ajoute 30 minutes ou moins est refusee automatiquement
      const plus = Number(b.newMin) - Number(b.oldMin);
      const auto = !conge && isFinite(plus) && plus > 0 && plus <= 30;
      const now = txt_(new Date().toISOString());
      s.appendRow([id, now, txt_(b.who, 80), txt_(b.name, 80), txt_(b.day, 10), txt_(b.old), txt_(b.asked), txt_(b.comment, 500),
        auto ? 'refus\u00e9e' : 'attente', auto ? now : '', conge ? 'cong\u00e9' : 'modification', auto ? 'auto' : '']);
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
      return reponse_({ ok: true });
    }
    return reponse_({ ok: false, error: 'action' });
  } catch (err) {
    return reponse_({ ok: false, error: 'serveur' });
  } finally {
    lock.releaseLock();
  }
}
