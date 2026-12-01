/**
 * Heures Zeghoudi Abdelkader : sauvegarde dans ce Google Sheet.
 * À coller dans Extensions > Apps Script, puis Déployer > Nouveau déploiement > Application Web
 * (Exécuter en tant que : moi ; Qui a accès : Tout le monde).
 * Chaque journée saisie dans l'appli devient une ligne de l'onglet APPLI.
 */
const ONGLET = 'APPLI';
const COLS = ['Date','Jour','Heure de Début','Heure de Fin','Total Heures','Repas du Midi','Découché','Férié','Repos','Repas forcé','Mis à jour'];
const JOURS = ['dimanche','lundi','mardi','mercredi','jeudi','vendredi','samedi'];
const NOVEMBRE_2026 = {
 "2026-11-02": {
  "debut": "07:30",
  "fin": "20:30",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-03": {
  "debut": "08:30",
  "fin": "20:00",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-04": {
  "debut": "06:30",
  "fin": "17:50",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-05": {
  "debut": "06:30",
  "fin": "16:00",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-06": {
  "debut": "09:00",
  "fin": "19:15",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-07": {
  "debut": "08:00",
  "fin": "20:00",
  "decouche": false,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-09": {
  "debut": "18:40",
  "fin": "23:30",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-10": {
  "debut": "08:00",
  "fin": "19:10",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": true
 },
 "2026-11-11": {
  "debut": "08:00",
  "fin": "17:40",
  "decouche": true,
  "ferie": true,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-12": {
  "debut": "07:15",
  "fin": "17:40",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-13": {
  "debut": "04:00",
  "fin": "13:20",
  "decouche": false,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-15": {
  "debut": "10:45",
  "fin": "21:10",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-16": {
  "debut": "08:00",
  "fin": "21:00",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-17": {
  "debut": "08:30",
  "fin": "19:00",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-18": {
  "debut": "07:30",
  "fin": "18:00",
  "decouche": false,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-19": {
  "debut": "07:30",
  "fin": "15:30",
  "decouche": false,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-22": {
  "debut": "09:00",
  "fin": "01:00",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-23": {
  "debut": "09:00",
  "fin": "22:10",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-24": {
  "debut": "09:00",
  "fin": "17:30",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-25": {
  "debut": "09:00",
  "fin": "17:30",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-26": {
  "debut": "07:00",
  "fin": "13:00",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-27": {
  "debut": "07:30",
  "fin": "21:30",
  "decouche": false,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 },
 "2026-11-30": {
  "debut": "09:00",
  "fin": "19:30",
  "decouche": true,
  "ferie": false,
  "lieu": "",
  "repos": false,
  "repas": null
 }
};

function feuille_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ONGLET);
  if (!sh) {
    sh = ss.insertSheet(ONGLET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#ffd400');
    sh.setFrozenRows(1);
    sh.getRange('A:D').setNumberFormat('@');
    const lignes = Object.keys(NOVEMBRE_2026).map(k => ligne_(k, Object.assign({total: total_(NOVEMBRE_2026[k])}, NOVEMBRE_2026[k])));
    if (lignes.length) sh.getRange(2, 1, lignes.length, COLS.length).setValues(lignes);
  }
  return sh;
}
function total_(j) {
  if (!j.debut || !j.fin || j.repos) return '00:00:00';
  const m = s => { const p = s.split(':'); return +p[0] * 60 + +p[1]; };
  let d = m(j.fin) - m(j.debut); if (d < 0) d += 1440;
  const z = n => ('0' + n).slice(-2);
  return z(Math.floor(d / 60)) + ':' + z(d % 60) + ':00';
}
function ligne_(k, j) {
  const p = k.split('-');
  const jour = JOURS[new Date(+p[0], +p[1] - 1, +p[2]).getDay()];
  const repasCalc = (typeof j.repasCalc === 'boolean') ? j.repasCalc : (typeof j.repas === 'boolean' ? j.repas : '');
  return [k, jour, j.debut || '', j.fin || '', j.total || total_(j), repasCalc, !!j.decouche, !!j.ferie, !!j.repos,
          typeof j.repas === 'boolean' ? j.repas : '', new Date()];
}
function tout_() {
  const sh = feuille_();
  const n = sh.getLastRow() - 1;
  const out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, COLS.length).getDisplayValues().forEach(r => {
    const k = r[0]; if (!/^\d{4}-\d\d-\d\d$/.test(k)) return;
    const hm = v => { const m = String(v).match(/(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : ''; };
    out[k] = { debut: hm(r[2]), fin: hm(r[3]), decouche: r[6] === 'TRUE', ferie: r[7] === 'TRUE', repos: r[8] === 'TRUE',
               repas: r[9] === 'TRUE' ? true : (r[9] === 'FALSE' ? false : null) };
  });
  return out;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  return json_({ ok: true, jours: tout_() });
}
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const jours = body.jours || {};
    const sh = feuille_();
    const n = sh.getLastRow() - 1;
    const cles = n > 0 ? sh.getRange(2, 1, n, 1).getDisplayValues().map(r => r[0]) : [];
    Object.keys(jours).forEach(k => {
      if (!/^\d{4}-\d\d-\d\d$/.test(k)) return;
      const l = ligne_(k, jours[k]);
      const i = cles.indexOf(k);
      if (i >= 0) sh.getRange(i + 2, 1, 1, COLS.length).setValues([l]);
      else { sh.appendRow(l); cles.push(k); }
    });
    sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), COLS.length).sort(1);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, erreur: String(err) });
  } finally { lock.releaseLock(); }
}
/** À lancer une fois à la main (bouton Exécuter) pour créer l'onglet et autoriser le script. */
function installer() { feuille_(); }
