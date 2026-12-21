/**
 * (v4 : la suppression retrouve bien la ligne (millisecondes ignorées) et la liste renvoie l'identifiant exact)
 * Sauvegarde horodatée des relevés du planificateur de bonus.
 * À coller dans Extensions > Apps Script d'un Google Sheet, puis
 * Déployer > Nouveau déploiement > Application Web
 *   Exécuter en tant que : Moi
 *   Qui a accès : Tout le monde
 */
const SHEET_NAME = 'Releves';

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Reçu le (serveur)', 'Saisi le (appareil)', 'Heures en ligne', 'Nouveaux membres', 'Langue', 'Identifiant']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'add') return add_(p);
  if (p.action === 'del') return del_(p);
  if (p.action === 'setcfg') return setcfg_(p);
  return list_();
}

// Ajoute une ligne. L'identifiant (t) évite les doublons si la page renvoie deux fois le même relevé.
function add_(p) {
  const t = Number(p.t), h = Number(p.h), m = Number(p.m);
  if (!isFinite(t) || !isFinite(h) || !isFinite(m) || h < 0 || h > 500 || m < 0 || m > 5000) {
    return out_({ ok: false, error: 'invalid' });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const from = Math.max(2, last - 200);
      const ids = sh.getRange(from, 6, last - from + 1, 1).getValues().flat();
      if (ids.indexOf(t) !== -1) return out_({ ok: true, duplicate: true });
    }
    sh.appendRow([new Date(), new Date(t), h, m, String(p.lang || '').slice(0, 2), t]);
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

// Supprime la ou les lignes dont l'identifiant (t) correspond : utilisé par le bouton « Supprimer » de la page.
function del_(p) {
  const t = Number(p.t);
  if (!isFinite(t)) return out_({ ok: false, error: 'invalid' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const last = sh.getLastRow();
    let n = 0;
    if (last > 1) {
      const ids = sh.getRange(2, 6, last - 1, 1).getValues().flat();
      const sec = Math.floor(t / 1000);
      for (let i = ids.length - 1; i >= 0; i--) {
        // même seconde : la feuille perd les millisecondes de l'heure affichée
        if (Math.floor(Number(ids[i]) / 1000) === sec) { sh.deleteRow(i + 2); n++; }
      }
    }
    return out_({ ok: true, deleted: n });
  } finally {
    lock.releaseLock();
  }
}

// Enregistre les réglages de la page (JSON court) dans l'onglet « Reglages », cellule A2.
function setcfg_(p) {
  const v = String(p.v || '');
  let c;
  try { c = JSON.parse(v); } catch (err) { return out_({ ok: false, error: 'json' }); }
  if (!c || typeof c !== 'object' || v.length > 300) return out_({ ok: false, error: 'invalid' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Reglages');
    if (!sh) { sh = ss.insertSheet('Reglages'); sh.appendRow(['Réglages (JSON)', 'Modifié le']); }
    sh.getRange(2, 1, 1, 2).setValues([[v, new Date()]]);
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function getCfg_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Reglages');
  if (!sh || sh.getLastRow() < 2) return null;
  try { return JSON.parse(String(sh.getRange(2, 1).getValue())); } catch (err) { return null; }
}

// Renvoie tout l'historique, pour restaurer la page sur un autre appareil.
function list_() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return out_({ hist: [], cfg: getCfg_() });
  const rows = sh.getRange(2, 2, last - 1, 5).getValues();   // colonnes B à F : saisi le, heures, membres, langue, identifiant
  const hist = rows
    .map(r => ({ t: isFinite(Number(r[4])) && Number(r[4]) > 0 ? Number(r[4]) : new Date(r[0]).getTime(), h: Number(r[1]), m: Number(r[2]) }))
    .filter(r => isFinite(r.t) && isFinite(r.h) && isFinite(r.m));
  return out_({ hist: hist, cfg: getCfg_() });
}
