/**
 * HydraCompt 1.0 – sauvegarde Excel en temps réel sur Google Drive (HYDRAGEC INTERNATIONAL)
 * Un seul fichier « HydraCompt - Données.xlsx » dans le dossier Drive « HydraCompt Sauvegardes ».
 * Le script vérifie la base chaque minute ; dès qu'une saisie est ajoutée, modifiée ou supprimée,
 * le fichier est régénéré (même fichier, même lien ; l'historique reste dans « Gérer les versions » de Drive).
 * Lancer une fois « installer ». Le script lit les données, il ne modifie jamais HydraCompt.
 */
var PROJET = 'hydracompt';
var DOSSIER = 'HydraCompt Sauvegardes';
var FICHIER = 'HydraCompt - Données.xlsx';
var BASE = 'https://firestore.googleapis.com/v1/projects/' + PROJET + '/databases/(default)/documents/';
var XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

var DEPTS = [['gc', 'Génie Civil et BTP'], ['formation', 'Formation et Renforcement des capacités'], ['tech', 'Technologie et E-commerce'],
  ['transport', 'Transport'], ['recherche', 'Recherche appliquée'], ['admin', 'Administration et frais généraux']];
var CATS = {'705': 'Travaux facturés (BTP)', '706': 'Études et ingénierie', '7062': 'Formations', '701': 'Ventes de marchandises, e-commerce',
  '7063': 'Transport et locations', '75': 'Autres produits', '77': 'Produits financiers', '462': 'Apports des associés', '16': 'Emprunt reçu',
  '602': 'Matériaux de construction', '6056': 'Petit matériel et outillage', '605': 'Carburant, eau, électricité', '61': 'Transport et déplacements',
  '622': 'Locations (engins, bureaux)', '621': 'Sous-traitance', '632': 'Honoraires', '627': 'Publicité et communication', '628': 'Unités-internet-IA',
  '64': 'Impôts et taxes', '66': "Main-d'œuvre DS (déboursé sec)", '661': 'Salaires encadrement', '631': 'Frais bancaires', '65': 'Autres charges',
  '2': 'Investissements', '4621': 'Retraits des associés', '166': "Remboursement d'emprunt"};
var HORS_RESULTAT = {'462': 1, '16': 1, '2': 1, '4621': 1, '166': 1};
var COMPTES = [['caisse', 'Caisse (espèces)'], ['banque', 'Banque'], ['om', 'Orange Money'], ['wave', 'Wave'], ['mtn', 'MTN MoMo'], ['moov', 'Moov Money']];
var STATUTS = {prep: 'En préparation', cours: 'En cours', termine: 'Terminé'};
var TYPES = {recette: 'Recette', depense: 'Dépense', virement: 'Virement'};
var MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
var MARINE = '#0b1d36', OR = '#c8962e', CLAIR = '#eef2f7';

/* ---------- installation ---------- */
function installer() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('verifier').timeBased().everyMinutes(1).create();
  PropertiesService.getScriptProperties().deleteProperty('signature');
  verifier();
}

/* Appelée par HydraCompt à chaque saisie ou modification (temps réel), et chaque minute par sécurité */
function doPost() { verifier(); return ContentService.createTextOutput('ok'); }
function doGet() { verifier(); return ContentService.createTextOutput('ok'); }

function verifier() {
  var props = PropertiesService.getScriptProperties();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(500)) { props.setProperty('encore', '1'); return; }
  try {
    do {
      props.deleteProperty('encore');
      var sig = signature();
      if (sig !== props.getProperty('signature')) { sauvegarder(); props.setProperty('signature', sig); }
    } while (props.getProperty('encore'));
  } finally { lock.releaseLock(); }
}

/* ---------- lecture Firestore ---------- */
function api(url, opt) {
  opt = opt || {};
  opt.headers = {Authorization: 'Bearer ' + ScriptApp.getOAuthToken()};
  opt.muteHttpExceptions = true;
  return UrlFetchApp.fetch(url, opt);
}
function val(v) {
  if (v == null) return null;
  if ('stringValue' in v) return v.stringValue;
  if ('integerValue' in v) return Number(v.integerValue);
  if ('doubleValue' in v) return v.doubleValue;
  if ('booleanValue' in v) return v.booleanValue;
  if ('timestampValue' in v) return v.timestampValue;
  if ('mapValue' in v) return champs(v.mapValue.fields || {});
  if ('arrayValue' in v) return (v.arrayValue.values || []).map(val);
  return null;
}
function champs(f) { var o = {}; Object.keys(f).forEach(function (k) { o[k] = val(f[k]); }); return o; }
function lister(col, leger) {
  var out = [], page = '';
  do {
    var r = api(BASE + col + '?pageSize=300' + (leger ? '&mask.fieldPaths=__x' : '') + (page ? '&pageToken=' + page : ''));
    var j = JSON.parse(r.getContentText());
    if (j.error) throw new Error(col + ' : ' + j.error.message);
    (j.documents || []).forEach(function (d) { var o = leger ? {} : champs(d.fields || {}); o.id = d.name.split('/').pop(); o._u = d.updateTime; out.push(o); });
    page = j.nextPageToken || '';
  } while (page);
  return out;
}
function config() {
  var j = JSON.parse(api(BASE + 'config/main').getContentText());
  return j.fields ? {data: champs(j.fields), u: j.updateTime} : {data: {}, u: ''};
}
function signature() {
  var s = ['ops', 'projets', 'factures', 'corbeille'].map(function (c) {
    var l = lister(c, true), m = '';
    l.forEach(function (d) { if (d._u > m) m = d._u; });
    return c + ':' + l.length + ':' + m;
  });
  s.push('cfg:' + config().u);
  return s.join('|');
}

/* ---------- outils ---------- */
function date(s) { if (!s) return ''; var p = String(s).slice(0, 10).split('-'); return p.length === 3 ? new Date(+p[0], +p[1] - 1, +p[2]) : s; }
function quand(v) { return v ? new Date(typeof v === 'number' ? v : Date.parse(v)) : ''; }
function n(x) { return +x || 0; }
function entete(r, nb) { r.offset(0, 0, 1, nb).setFontWeight('bold').setBackground(MARINE).setFontColor('#ffffff').setVerticalAlignment('middle').setWrap(true); }

/* Feuille de données : en-tête, filtre, volets figés, formats */
function feuille(ss, nom, titres, lignes, formats) {
  var sh = ss.insertSheet(nom);
  var rows = [titres].concat(lignes.length ? lignes : [titres.map(function () { return ''; })]);
  sh.getRange(1, 1, rows.length, titres.length).setValues(rows);
  entete(sh.getRange(1, 1), titres.length);
  sh.setRowHeight(1, 34);
  sh.setFrozenRows(1);
  titres.forEach(function (t, c) {
    var f = (formats || {})[t] || (/FCFA/.test(t) ? '#,##0' : null);
    if (f) sh.getRange(2, c + 1, rows.length - 1, 1).setNumberFormat(f);
  });
  sh.getRange(1, 1, rows.length, titres.length).createFilter();
  if (lignes.length) sh.getRange(1, 1, rows.length, titres.length).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
  sh.autoResizeColumns(1, titres.length);
  for (var c = 1; c <= titres.length; c++) if (sh.getColumnWidth(c) > 320) sh.setColumnWidth(c, 320);
  return sh;
}

/* Bloc de tableau dans le tableau de bord */
function bloc(sh, ligne, titre, titres, lignes, total, formats) {
  sh.getRange(ligne, 1).setValue(titre).setFontWeight('bold').setFontSize(12).setFontColor(MARINE);
  var h = sh.getRange(ligne + 1, 1, 1, titres.length).setValues([titres]);
  entete(h, titres.length);
  var corps = lignes.slice();
  if (total) corps.push(total);
  if (corps.length) {
    var r = sh.getRange(ligne + 2, 1, corps.length, titres.length).setValues(corps);
    r.setBorder(true, true, true, true, true, true, '#d0d7e2', SpreadsheetApp.BorderStyle.SOLID);
    titres.forEach(function (t, c) { sh.getRange(ligne + 2, c + 1, corps.length, 1).setNumberFormat((formats || {})[c] || (c ? '#,##0' : '@')); });
    if (total) sh.getRange(ligne + 1 + corps.length, 1, 1, titres.length).setFontWeight('bold').setBackground(CLAIR);
  }
  return ligne + 3 + corps.length;
}

/* ---------- génération du fichier ---------- */
function sauvegarder() {
  var ops = lister('ops'), prj = lister('projets'), fac = lister('factures'), corb = lister('corbeille'), mem = lister('membres');
  var cfg = config().data;
  var nomP = {}; prj.forEach(function (p) { nomP[p.id] = p.nom; });
  var qui = {}; mem.forEach(function (m) { qui[m.id] = m.nom || m.email; });
  var dep = {}; DEPTS.forEach(function (d) { dep[d[0]] = d[1]; });
  var comptes = (cfg.comptes && cfg.comptes.length ? cfg.comptes.map(function (c) { return [c.id, c.nom, n(c.init)]; }) : COMPTES.map(function (c) { return [c[0], c[1], 0]; }));
  var cpt = {}; comptes.forEach(function (c) { cpt[c[0]] = c[1]; });
  var projet = function (id) { return nomP[id] || (String(id || '').indexOf('fonct-') === 0 ? 'Dépenses de fonctionnement' : (id || '')); };
  var reel = ops.filter(function (o) { return !o.ex; });
  var res = function (o) { return o.type !== 'virement' && !HORS_RESULTAT[o.cat]; };
  ops.sort(function (a, b) { return String(a.date || '').localeCompare(String(b.date || '')) || n(a.at) - n(b.at); });

  var ss = SpreadsheetApp.create('HydraCompt_tmp_' + Date.now());
  var tb = ss.getSheets()[0].setName('Tableau de bord');

  /* Journal complet */
  var J = ['Date', 'Année', 'Mois', 'Type', 'Département', 'Projet', 'Code', 'Catégorie', 'Libellé', 'Travaux effectués', 'Montant (FCFA)',
    'Entrée (FCFA)', 'Sortie (FCFA)', 'TVA (FCFA)', 'Compte', 'Vers le compte', 'Tiers / client', 'Bénéficiaire', 'N° de pièce', 'Compte dans le résultat',
    'Exemple', 'Saisi par', 'Saisi le', 'Identifiant'];
  var lig = ops.map(function (o) {
    var m = n(o.montant), d = String(o.date || '');
    return [date(o.date), d.slice(0, 4), d.slice(0, 7), TYPES[o.type] || o.type || '', dep[o.dept] || o.dept || '', projet(o.projet), o.cat || '', CATS[o.cat] || '',
      o.lib || '', o.trav || '', m, o.type === 'recette' ? m : '', o.type === 'depense' ? m : '', n(o.tva) || '', cpt[o.compte] || o.compte || '', cpt[o.vers] || o.vers || '',
      o.tiers || '', o.ben || '', o.piece || '', res(o) ? 'oui' : 'non', o.ex ? 'oui' : '', qui[o.by] || '', quand(o.at), o.id];
  });
  var fmt = {'Date': 'dd/mm/yyyy', 'Saisi le': 'dd/mm/yyyy hh:mm'};
  feuille(ss, 'Journal', J, lig, fmt);
  var garder = function (type, cols) { var ix = cols.map(function (c) { return J.indexOf(c); }); return lig.filter(function (l, i) { return ops[i].type === type; }).map(function (l) { return ix.map(function (k) { return l[k]; }); }); };
  var RC = ['Date', 'Mois', 'Département', 'Projet', 'Code', 'Catégorie', 'Libellé', 'Tiers / client', 'Montant (FCFA)', 'TVA (FCFA)', 'Compte', 'N° de pièce', 'Compte dans le résultat', 'Saisi par'];
  var DC = ['Date', 'Mois', 'Département', 'Projet', 'Code', 'Catégorie', 'Libellé', 'Travaux effectués', 'Bénéficiaire', 'Montant (FCFA)', 'TVA (FCFA)', 'Compte', 'N° de pièce', 'Compte dans le résultat', 'Saisi par'];
  var VC = ['Date', 'Libellé', 'Compte', 'Vers le compte', 'Montant (FCFA)', 'N° de pièce', 'Saisi par'];
  feuille(ss, 'Recettes', RC, garder('recette', RC), fmt);
  feuille(ss, 'Dépenses', DC, garder('depense', DC), fmt);
  feuille(ss, 'Virements', VC, garder('virement', VC), fmt);

  /* Projets */
  var PC = ['Projet', 'Département', 'Client', 'Statut', 'Montant DQE (FCFA)', 'Encaissé (FCFA)', 'Reste à encaisser sur le DQE (FCFA)', '% encaissé',
    'Dépenses (FCFA)', 'Résultat (FCFA)', 'Marge', 'Nombre de saisies', 'Exemple', 'Identifiant'];
  var pl = prj.map(function (p) {
    var r = 0, d = 0, k = 0;
    ops.forEach(function (o) { if (o.projet !== p.id || o.type === 'virement') return; k++; if (o.type === 'recette') r += n(o.montant); else d += n(o.montant); });
    var b = n(p.budget);
    return [p.nom || '', dep[p.dept] || p.dept || '', p.client || '', STATUTS[p.statut] || p.statut || '', b || '', r, b ? Math.max(0, b - r) : '', b ? r / b : '', d, r - d, r ? (r - d) / r : '', k, p.ex ? 'oui' : '', p.id];
  });
  pl.sort(function (a, b) { var q = function (x) { return /^\s*reliquat/i.test(x[0]) ? 0 : 1; }; return q(a) - q(b) || String(a[1]).localeCompare(String(b[1])) || String(a[0]).localeCompare(String(b[0])); });
  feuille(ss, 'Projets', PC, pl, {'% encaissé': '0%', 'Marge': '0%'});

  /* Factures */
  feuille(ss, 'Factures', ['N°', 'Date', 'Département', 'Projet', 'Client', 'Montant HT (FCFA)', 'TVA (FCFA)', 'Montant TTC (FCFA)', 'Statut', 'Identifiant'],
    fac.map(function (f) { return [f.num || '', date(f.date), dep[f.dept] || f.dept || '', projet(f.projet), f.client || '', n(f.ht), n(f.tva), n(f.ht) + n(f.tva), f.statut || '', f.id]; }), fmt);

  /* Corbeille */
  feuille(ss, 'Corbeille', ['Élément supprimé', 'Supprimé le', 'Par', 'Identifiant'],
    corb.map(function (t) { return [t.l || '', quand(t.at), qui[t.by] || '', t.id]; }), {'Supprimé le': 'dd/mm/yyyy hh:mm'});

  /* ---------- Tableau de bord ---------- */
  var ca = 0, ch = 0, hors = 0;
  reel.forEach(function (o) { if (o.type === 'virement') return; if (res(o)) { if (o.type === 'recette') ca += n(o.montant); else ch += n(o.montant); } else hors += (o.type === 'recette' ? 1 : -1) * n(o.montant); });
  var sol = {}; comptes.forEach(function (c) { sol[c[0]] = {i: c[2], e: 0, s: 0}; });
  var S = function (id) { return sol[id] || (sol[id] = {i: 0, e: 0, s: 0}); };
  reel.forEach(function (o) {
    var m = n(o.montant);
    if (o.type === 'recette') S(o.compte).e += m; else if (o.type === 'depense') S(o.compte).s += m;
    else if (o.type === 'virement') { S(o.compte).s += m; S(o.vers).e += m; }
  });
  var treso = 0; Object.keys(sol).forEach(function (k) { treso += sol[k].i + sol[k].e - sol[k].s; });

  tb.getRange('A1').setValue('HYDRAGEC INTERNATIONAL — HydraCompt : sauvegarde des données').setFontSize(16).setFontWeight('bold').setFontColor(MARINE);
  tb.getRange('A2').setValue('Mise à jour automatique le ' + Utilities.formatDate(new Date(), 'Africa/Abidjan', 'dd/MM/yyyy à HH:mm') +
    ' — ' + reel.length + ' saisies, ' + prj.length + ' projets. Les données d\'exemple sont exclues des totaux.').setFontColor('#5a6b80');
  var K = [['Chiffre d\'affaires', ca], ['Dépenses d\'exploitation', ch], ['Résultat', ca - ch], ['Apports, emprunts et investissements (net)', hors], ['Trésorerie totale', treso]];
  tb.getRange(4, 1, 1, 5).setValues([K.map(function (k) { return k[0]; })]).setFontColor('#5a6b80').setFontSize(9).setWrap(true).setBackground(CLAIR);
  tb.getRange(5, 1, 1, 5).setValues([K.map(function (k) { return k[1]; })]).setNumberFormat('#,##0" F"').setFontSize(14).setFontWeight('bold').setFontColor(MARINE).setBackground(CLAIR);
  tb.getRange(5, 3).setFontColor(ca - ch < 0 ? '#c0392b' : '#1e8449');
  tb.getRange(4, 1, 2, 5).setBorder(true, true, true, true, true, false, OR, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  var L = 7, pct = {4: '0.0%'};
  /* par département */
  var tD = [0, 0];
  var rd = DEPTS.map(function (d) {
    var r = 0, x = 0; reel.forEach(function (o) { if (o.dept === d[0] && res(o)) { if (o.type === 'recette') r += n(o.montant); else x += n(o.montant); } });
    tD[0] += r; tD[1] += x; return [d[1], r, x, r - x, r ? (r - x) / r : ''];
  });
  L = bloc(tb, L, 'Résultat par département', ['Département', 'Recettes (FCFA)', 'Dépenses (FCFA)', 'Résultat (FCFA)', 'Marge'], rd,
    ['TOTAL', tD[0], tD[1], tD[0] - tD[1], tD[0] ? (tD[0] - tD[1]) / tD[0] : ''], pct);

  /* par mois */
  var mm = {};
  reel.forEach(function (o) { if (!res(o) || !o.date) return; var k = String(o.date).slice(0, 7); mm[k] = mm[k] || [0, 0]; mm[k][o.type === 'recette' ? 0 : 1] += n(o.montant); });
  var cum = 0;
  var rm = Object.keys(mm).sort().map(function (k) { var v = mm[k]; cum += v[0] - v[1]; return [MOIS[+k.slice(5, 7) - 1] + ' ' + k.slice(0, 4), v[0], v[1], v[0] - v[1], cum]; });
  L = bloc(tb, L, 'Évolution mensuelle', ['Mois', 'Recettes (FCFA)', 'Dépenses (FCFA)', 'Résultat du mois (FCFA)', 'Résultat cumulé (FCFA)'], rm,
    ['TOTAL', tD[0], tD[1], tD[0] - tD[1], ''], {4: '#,##0'});

  /* trésorerie */
  var tt = [0, 0, 0, 0];
  var rt = Object.keys(sol).map(function (k) { var s = sol[k], f = s.i + s.e - s.s; tt[0] += s.i; tt[1] += s.e; tt[2] += s.s; tt[3] += f; return [cpt[k] || k, s.i, s.e, s.s, f]; });
  L = bloc(tb, L, 'Trésorerie par compte', ['Compte', 'Solde initial (FCFA)', 'Entrées (FCFA)', 'Sorties (FCFA)', 'Solde actuel (FCFA)'], rt, ['TOTAL'].concat(tt), {4: '#,##0'});

  /* dépenses par catégorie */
  var cc = {};
  reel.forEach(function (o) { if (o.type === 'depense') cc[o.cat] = (cc[o.cat] || 0) + n(o.montant); });
  var totD = 0; Object.keys(cc).forEach(function (k) { totD += cc[k]; });
  var rc = Object.keys(cc).sort(function (a, b) { return cc[b] - cc[a]; }).map(function (k) { return [(CATS[k] || k) + ' (' + k + ')', cc[k], totD ? cc[k] / totD : '', HORS_RESULTAT[k] ? 'non' : 'oui', '']; });
  L = bloc(tb, L, 'Dépenses par catégorie', ['Catégorie', 'Montant (FCFA)', 'Part', 'Dans le résultat', ''], rc, ['TOTAL', totD, totD ? 1 : '', '', ''], {2: '0.0%', 3: '@', 4: '@'});

  /* projets en cours : reste à encaisser */
  var rp = pl.filter(function (p) { return p[4] && p[12] !== 'oui'; }).map(function (p) { return [p[0], p[4], p[5], p[6], p[7]]; });
  bloc(tb, L, 'Suivi des marchés (DQE)', ['Projet', 'Montant DQE (FCFA)', 'Encaissé (FCFA)', 'Reste à encaisser (FCFA)', '% encaissé'], rp, null, {4: '0%'});

  tb.setColumnWidth(1, 300); for (var c = 2; c <= 5; c++) tb.setColumnWidth(c, 170);
  tb.setHiddenGridlines(true);
  SpreadsheetApp.flush();

  /* ---------- export Excel : un seul fichier, toujours le même ---------- */
  var blob = api('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx').getBlob();
  api('https://www.googleapis.com/drive/v3/files/' + ss.getId(), {method: 'delete'});
  var dossier = (function () { var it = DriveApp.getFoldersByName(DOSSIER); return it.hasNext() ? it.next() : DriveApp.createFolder(DOSSIER); })();
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('fichier');
  var maj = function (fid) { return api('https://www.googleapis.com/upload/drive/v3/files/' + fid + '?uploadType=media', {method: 'patch', contentType: XLSX, payload: blob.getBytes()}).getResponseCode() === 200; };
  if (!id || !maj(id)) {
    var it = dossier.getFilesByName(FICHIER);
    if (it.hasNext()) { id = it.next().getId(); maj(id); }
    else id = dossier.createFile(blob.setName(FICHIER).setContentType(XLSX)).getId();
    props.setProperty('fichier', id);
  }
  console.log('Fichier mis à jour : ' + FICHIER + ' (' + ops.length + ' saisies, ' + prj.length + ' projets)');
}
