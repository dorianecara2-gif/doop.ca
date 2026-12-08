/**
 * DOOP studio — reçoit les inscriptions du site doop-studio.ca
 * et les ajoute comme une ligne dans cette Google Sheet.
 *
 * À coller dans : Google Sheet → Extensions → Apps Script.
 * Puis : Déployer → Nouveau déploiement → Application Web
 *        Exécuter en tant que : Moi · Accès : Tout le monde.
 */
const ONGLET = "Inscriptions";
const COLONNES = ["date", "email", "consentement", "langue", "patrons"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(ONGLET) || ss.insertSheet(ONGLET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(COLONNES);
      sh.getRange(1, 1, 1, COLONNES.length).setFontWeight("bold");
      sh.setFrozenRows(1);
    }
    const p = (e && e.parameter) || {};
    const email = String(p.email || "").trim().slice(0, 200);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return out_({ ok: false });
    sh.appendRow([
      new Date(),
      email,
      p.consentement === "oui" ? "oui" : "non",
      String(p.langue || "").slice(0, 5),
      String(p.patrons || "").slice(0, 200),
    ]);
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out_({ ok: true, info: "DOOP inscriptions : en ligne" });
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
