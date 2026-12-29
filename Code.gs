/**
 * LLIGA DE LA PLACA · La Panxa del Bou
 * Backend (Google Apps Script) que guarda les dades en un Google Sheets.
 *
 * INSTAL·LACIÓ (5 minuts):
 *  1. Crea un Google Sheets nou > Extensions > Apps Script.
 *  2. Enganxa aquest codi (esborra el que hi hagi).
 *  3. Executa la funció `setup` una vegada (accepta els permisos).
 *  4. Al Sheets, pestanya "Config": canvia `pin_admin` i, si vols, posa `inici` i `fi`
 *     (data i hora ISO, p. ex. 2026-11-09T09:00:00 i 2026-11-12T23:00:00).
 *  5. Desplega > Nou desplegament > Aplicació web:
 *       Executa com: Jo  ·  Qui hi té accés: Qualsevol persona.
 *  6. Copia la URL acabada en /exec i enganxa-la a `API` dins de index.html.
 */

const CATS = {
  ABS_M: 'Absolut Masc.',
  ABS_F: 'Absoluta Fem.',
  MAS_M: 'Màster Masc.',
  MAS_F: 'Màster Fem.',
  S18_M: 'Sub 18 Masc.',
  S18_F: 'Sub 18 Fem.'
};
const NUM_VIES = 20;
const FINALISTES = 6;

function setup() {
  const ss = SpreadsheetApp.getActive();
  [
    ['Participants', ['Codi', 'Nom', 'Categoria', 'Alta', 'Pagat']],
    ['Registres', ['Data', 'Codi', 'Via', 'Anul·lat']],
    ['Vies', ['Via', 'Nom', 'Text', 'Foto', 'Equipada']],
    ['Config', ['Clau', 'Valor']]
  ].forEach(function (x) {
    const s = ss.getSheetByName(x[0]) || ss.insertSheet(x[0]);
    if (s.getLastRow() === 0) s.appendRow(x[1]);
  });
  const c = ss.getSheetByName('Config');
  if (c.getLastRow() < 2) {
    c.appendRow(['inici', '']);
    c.appendRow(['fi', '']);
    c.appendRow(['qr_obligatori', 'si']);
    c.appendRow(['autoinscripcio', 'si']);
    c.appendRow(['pin_admin', '1234']);
    c.appendRow(['secret', Utilities.getUuid()]);
  }
  const have = {};
  c.getDataRange().getValues().forEach(function (f) { have[f[0]] = true; });
  if (!have.jutge_F_codi) c.appendRow(['jutge_F_codi', codiJutge_()]);
  if (!have.jutge_M_codi) c.appendRow(['jutge_M_codi', codiJutge_()]);
}
function codiJutge_() { return String(Math.floor(1000 + Math.random() * 9000)); }

const VERSIO = 'v30 (registres: altes amb tarifa, cobraments i rectificacions amb historial, exportació)';

function doGet() {
  return ContentService.createTextOutput('Lliga de la placa: API activa · ' + VERSIO);
}

function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const r = JSON.parse(e.postData.contents);
    const escriu = !esLectura_(r);
    ESCRIU_ = escriu;
    if (escriu) lock.waitLock(20000);   // les lectures no fan cua: van més de pressa
    out = route_(r);
    if (escriu) neteja_(CLAUS_ESCRIPTURA_[r.action]);   // sense llista: tot
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

// accions que només llegeixen: no cal bloquejar res
const LECTURES_ = ['login', 'inici', 'usuari_existeix', 'vies', 'classificacio', 'publicacions', 'final_classificacio', 'avisos', 'perfil_public', 'repte', 'comentaris', 'duel_llista', 'avui',
  'pantalla', 'admin_participants', 'admin_tokens', 'admin_publicacions', 'admin_final', 'admin_avisos', 'admin_numeros', 'admin_export', 'admin_comentaris', 'mapa', 'admin_problemes', 'admin_talla_get', 'admin_talles_resum'];
function esLectura_(r) {
  if (r.action === 'rival') return r.nom === undefined;
  if (r.action === 'admin_repte') return !!r.llista;
  return LECTURES_.indexOf(r.action) >= 0;
}
// quina memòria s'ha de refrescar després de cada escriptura (el que no hi és, esborra tot)
const CLAUS_ESCRIPTURA_ = {
  marcar: ['reg', 'ale', 'duel'], anular: ['reg'], avis_ocultar: ['ocu', 'ale'], reaccio_perfil: ['ale'], rival: [],
  comentari_afegir: ['com'], comentari_esborrar: ['com'], duel_crear: ['duel', 'ale'], duel_respon: ['duel', 'ale'], duel_intent: ['duel', 'ale']
};
function route_(r) {
  resetMemo_();
  if (r.action === 'sessio_tanca') return sessioTanca_(r.token);
  if (r.token) { const e = resoldreToken_(r); if (e) return e; }
  if (r.action === 'sessio') return sessioRestaura_(r);
  const res = routeInner_(r);
  if (res && res.ok && !r.token && (r.action === 'login' || r.action === 'inici')) res.token = sessioCrea_(r, res);
  return res;
}
function routeInner_(r) {
  switch (r.action) {
    case 'login': return login_(r.usuari, r.codi);
    case 'inici': return inici_(r);
    case 'usuari_existeix': return usuariExisteix_(r.usuari);
    case 'autoinscripcio': return autoinscripcio_(r);
    case 'marcar': return marcar_(r);
    case 'anular': return anular_(r);
    case 'vies': return vies_();
    case 'classificacio': return classificacio_(r.codi);
    case 'perfil_guardar': return perfilGuardar_(r);
    case 'publicacions': return publicacions_(r);
    case 'publicar': return publicar_(r);
    case 'reaccionar': return reaccionar_(r);
    case 'pub_esborrar': return pubEsborrar_(r);
    case 'final_classificacio': return finalPublic_();
    case 'avisos': return avisosPart_(r);
    case 'perfil_public': return perfilPublic_(r);
    case 'avis_ocultar': return avisOcultar_(r);
    case 'reaccio_perfil': return reaccioPerfil_(r);
    case 'avui': return avuiPublic_(r);
    case 'rival': return rival_(r);
    case 'repte': return { ok: true, repte: repteInfo_(r.codi) };
    case 'comentaris': return comentaris_(r);
    case 'comentari_afegir': return comentariAfegir_(r);
    case 'comentari_esborrar': return comentariEsborrar_(r);
    case 'duel_crear': return duelCrear_(r);
    case 'duel_respon': return duelRespon_(r);
    case 'duel_intent': return duelIntent_(r);
    case 'duel_llista': return duelLlista_(r);
    case 'jutge_login': return jutgeLogin_(r);
    case 'jutge_marca': return jutgeMarca_(r);
    case 'mapa': return { ok: true, mapa: mapa_() };
    case 'reportar': return reportar_(r);
  }
  if (r.pin !== cfg_().pin_admin) return { ok: false, error: 'PIN incorrecte' };
  switch (r.action) {
    case 'admin_samarretes': return adminSamarretesLlista_();
    case 'admin_samarreta_guardar': return adminSamarretaGuardar_(r);
    case 'admin_talla_get': return adminTallaGet_(r);
    case 'admin_talla_guardar': return adminTallaGuardar_(r);
    case 'admin_talles_resum': return adminTallesResum_();
    case 'admin_pagaments': return adminPagamentsLlista_();
    case 'admin_pagament_afegir': return adminPagamentAfegir_(r);
    case 'admin_cobrar': return adminCobrar_(r);
    case 'admin_rectificar': return adminRectificar_(r);
    case 'admin_registres': return adminRegistres_();
    case 'admin_problemes': return adminProblemes_();
    case 'admin_problema_estat': return adminProblemaEstat_(r);
    case 'admin_mapa_guardar': return mapaGuardar_(r);
    case 'admin_perfil_guardar': return adminPerfilGuardar_(r);
    case 'pantalla': return { ok: true, rank: classificacio_(''), fin: finalPublic_(), act: activitat_(), actAvui: activitatAvui_(), topIns: tvTopIns_(), repte: repteInfo_('') };
    case 'admin_participants': return adminParticipants_();
    case 'admin_numeros': return adminNumeros_();
    case 'admin_export': return adminExport_(r);
    case 'admin_repte': return adminRepte_(r);
    case 'admin_comentaris': return adminComentaris_();
    case 'admin_comentari_esborrar': return adminComentariEsborrar_(r);
    case 'admin_crear': return adminCrear_(r);
    case 'admin_marcar': return adminMarcar_(r);
    case 'admin_tokens': return adminTokens_();
    case 'admin_vies_guardar': return adminViesGuardar_(r);
    case 'admin_vies_equipa_tot': return adminViesEquipaTot_(r);
    case 'admin_participant_editar': return adminParticipantEditar_(r);
    case 'admin_participant_esborrar': return adminParticipantEsborrar_(r);
    case 'admin_publicacions': return adminPublicacions_();
    case 'admin_pub_esborrar': return adminPubEsborrar_(r);
    case 'admin_final': return finalRanking_();
    case 'admin_avisos': return { ok: true, avisos: avisosLlista_() };
    case 'admin_avis_guardar': return adminAvisGuardar_(r);
    case 'admin_avis_esborrar': return adminAvisEsborrar_(r);
    case 'admin_final_marcar': return adminFinalMarcar_(r);
    case 'admin_final_confirma': return adminFinalConfirma_(r);
    case 'admin_final_punts': return adminFinalPunts_(r);
    case 'admin_dorsal': return adminDorsal_(r);
    case 'admin_final_finalitza': return adminFinalFinalitza_();
    case 'admin_final_nova': return adminFinalNova_();
    case 'admin_podis': return adminPodis_();
    case 'admin_podis_esborra': return adminPodisEsborra_(r);
    case 'admin_jutges': return adminJutges_();
    case 'admin_jutges_guardar': return adminJutgesGuardar_(r);
  }
  return { ok: false, error: 'Acció desconeguda' };
}

/* ---------- utilitats ---------- */

function sheet_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }

// Dins d'una mateixa petició cada full es llegeix una sola vegada. Cal cridar
// neteja_() just després de qualsevol escriptura a Config, Participants, Registres o Perfils.
// Memòria en dos nivells: dins de la petició (memo_) i compartida entre peticions (CacheService, 5 min).
// Qualsevol escriptura crida neteja_(), que esborra tots dos nivells.
let memo_ = {};
let frMemo_ = null;   // classificació de la final calculada una vegada per petició
const CACHE_TTL_ = 360;
const CACHE_CLAUS_ = ['cfg', 'part', 'reg', 'vies', 'avs', 'ale', 'ocu', 'rep', 'duel', 'com', 'fin'];
function cacheGet_(clau) {
  try {
    const ca = CacheService.getScriptCache(), n = ca.get('n_' + clau);
    if (n === null) return undefined;
    const keys = [];
    for (let i = 0; i < +n; i++) keys.push('c_' + clau + '_' + i);
    const parts = ca.getAll(keys);
    let t = '';
    for (let i = 0; i < +n; i++) { if (parts[keys[i]] === undefined) return undefined; t += parts[keys[i]]; }
    return JSON.parse(t);
  } catch (e) { return undefined; }
}
function cachePut_(clau, valor) {
  try {
    const ca = CacheService.getScriptCache(), t = JSON.stringify(valor), SZ = 30000, put = {};
    let n = 0;
    for (let i = 0; i < t.length; i += SZ) { put['c_' + clau + '_' + n] = t.slice(i, i + SZ); n++; }
    if (n > 60) return;   // massa gran: no es guarda
    put['n_' + clau] = String(n);
    ca.putAll(put, CACHE_TTL_);
  } catch (e) {}
}
function resetMemo_() { memo_ = {}; frMemo_ = null; }
// sense arguments esborra tota la memòria; amb una llista de claus només aquestes
function neteja_(claus) {
  memo_ = {};
  frMemo_ = null;
  try { CacheService.getScriptCache().removeAll((claus || CACHE_CLAUS_).map(function (k) { return 'n_' + k; })); } catch (e) {}
}
// valors d'un full sencer, amb memòria compartida (els fulls petits que es llegeixen a cada petició)
let ESCRIU_ = false;   // dins d'una petició que escriu, aquests fulls es llegeixen sempre de debò
function valors_(clau, nom) {
  const llegeix = function () {
    const s = SpreadsheetApp.getActive().getSheetByName(nom);
    return s ? s.getDataRange().getValues() : [];
  };
  return ESCRIU_ ? llegeix() : memoitza_(clau, llegeix);
}
function memoitza_(clau, f) {
  if (clau in memo_) return memo_[clau];
  if (CACHE_CLAUS_.indexOf(clau) >= 0) {
    const hit = cacheGet_(clau);
    if (hit !== undefined) return (memo_[clau] = hit);
    const v = f();
    cachePut_(clau, v);
    return (memo_[clau] = v);
  }
  return (memo_[clau] = f());
}

// Opcional: executa «activaEscalfament» una vegada des de l'editor perquè la memòria
// es refresqui cada 5 minuts (així l'entrada és ràpida també el primer cop del dia).
function escalfa() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    neteja_();
    fAvisos_(); fAlertes_(); fOcults_(); fReptes_(); fDuels_(); fRivals_(); fComent_(); fFinal_();   // que els fulls existeixin
    participants_(); registres_(); cfg_(); vies_();
    ['avs', 'Avisos', 'ale', 'Alertes', 'ocu', 'Ocults', 'rep', 'Reptes', 'duel', 'Duels', 'com', 'Comentaris', 'fin', 'Final'].forEach(function (x, i, a) { if (i % 2 === 0) valors_(x, a[i + 1]); });
  } catch (e) {} finally { try { lock.releaseLock(); } catch (x) {} }
}
function activaEscalfament() {
  ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'escalfa'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('escalfa').timeBased().everyMinutes(5).create();
}
// Si edites el Google Sheet a mà (p. ex. Config), executa-la per veure els canvis a l'instant.
function buidaMemoria() { neteja_(); }

function cfg_() {
  return memoitza_('cfg', function () {
    const v = sheet_('Config').getDataRange().getValues();
    const o = {};
    v.slice(1).forEach(function (f) { o[f[0]] = f[1]; });
    o.pin_admin = String(o.pin_admin);
    return o;
  });
}

function token_(via) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, cfg_().secret + ':' + via);
  return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); })
    .join('').slice(0, 8);
}

function participants_() {
  return memoitza_('part', function () {
    const perfils = perfils_();
    return sheet_('Participants').getDataRange().getValues().slice(1)
      .filter(function (f) { return f[0]; })
      .map(function (f) {
        const c = String(f[0]), pf = perfils[c] || {};
        // sense valor a «Pagat» (participants antics) = pagat
        const pagat = !(f[4] === false || String(f[4]).toUpperCase() === 'FALSE');
        return { codi: c, nom: pf.nom || f[1], nomBase: String(f[1] || ''), cat: f[2], foto: pf.foto || '', ig: pf.ig || '', pagat: pagat };
      });
  }).slice();
}

function registres_() {
  return memoitza_('reg', function () {
    return sheet_('Registres').getDataRange().getValues().slice(1)
      .filter(function (f) { return f[1] && f[3] !== true && f[3] !== 'TRUE'; })
      .map(function (f) {
        return { t: new Date(f[0]).toISOString(), codi: String(f[1]), via: Number(f[2]) };
      });
  }).slice();
}

function fetes_(codi) {
  const s = {};
  registres_().forEach(function (r) { if (r.codi === codi) s[r.via] = true; });
  return Object.keys(s).map(Number).sort(function (a, b) { return a - b; });
}

// per confirmar «Encadenada» cal escanejar el QR de la via (Config «qr_obligatori» = no ho desactiva)
function qrObligatori_() {
  const v = cfg_().qr_obligatori;
  return String(v === undefined || v === '' ? 'si' : v).toLowerCase() !== 'no';
}
// data de Config: accepta dd/mm/aaaa (fi del dia a les 23:59) o ISO (aaaa-mm-ddThh:mm)
function dataCfg_(v, fiDia) {
  if (v === undefined || v === null || String(v).trim() === '') return null;
  if (v instanceof Date) return v;
  const s = String(v).trim(), m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), fiDia ? 23 : 0, fiDia ? 59 : 0, 0);
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}
// tancament: si Config «tancament» existeix (p. ex. 2027-01-28T22:00:00+01:00), manen les 22:00; si no, el final de «fi»
function tancamentDate_() {
  const c = cfg_();
  return dataCfg_(c.tancament, false) || dataCfg_(c.fi, true);
}
function tancat_() {
  const t = tancamentDate_();
  return !!t && new Date() >= t;
}
function obert_() {
  const c = cfg_(), ara = new Date();
  const ini = dataCfg_(c.inici, false);
  if (ini && ara < ini) return false;
  if (tancat_()) return false;
  return true;
}

/* ---------- participants ---------- */

function normNom_(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
}

function autoOberta_() {
  return String(cfg_().autoinscripcio === undefined ? 'si' : cfg_().autoinscripcio).toLowerCase() !== 'no';
}

// Un participant nou es registra sol: es desa a Participants amb un codi que li donarà recepció
// Inscripció oberta des del QR o l'enllaç (mateix formulari que recepció).
const TALLA_RESERVA_FI_ = '2027-01-10';
function catPer_(edat, sexe) {
  const e = edat < 18 ? 'S18' : (edat >= 50 ? 'MAS' : 'ABS');   // sub 18 · màster (50+) · absoluta
  return e + '_' + sexe;
}
// Valida les dades d'una persona (inscripció pública i recepció) i en calcula la categoria, tarifa i reserva.
function dadesPersona_(r) {
  const nomP = netejaText_(String(r.nom || '').replace(/\s+/g, ' '), 30);
  const cognoms = netejaText_(String(r.cognoms || '').replace(/\s+/g, ' '), 40);
  if (nomP.length < 2 || cognoms.length < 2) return { ok: false, error: 'Escriu el nom i els cognoms' };
  const edat = Number(r.edat);
  if (!(edat >= 1 && edat <= 120 && Math.floor(edat) === edat)) return { ok: false, error: 'Escriu una edat vàlida' };
  const sexe = String(r.sexe || '').toUpperCase();
  if (sexe !== 'M' && sexe !== 'F') return { ok: false, error: 'Indica masculí o femení' };
  const soci = condicioSoci_(r.soci);
  if (soci === null) return { ok: false, error: 'Indica si és soci o no soci' };
  const dia = dataMadrid_();
  const tarifa = tarifaPer_(soci, dia);
  if (tarifa === null) return { ok: false, error: 'La inscripció no està oberta ara (tarifes del 4 al 28 de gener)' };
  const talla = String(r.talla || '').trim().toUpperCase();
  if (talla && TALLES_.indexOf(talla) < 0) return { ok: false, error: 'Talla no vàlida' };
  return { ok: true, nom: nomP + ' ' + cognoms, edat: edat, sexe: sexe, soci: soci, tarifa: tarifa, talla: talla,
    cat: catPer_(edat, sexe),
    // la talla es reserva fins al 10 de gener (inclòs); després queda subjecta a disponibilitat
    disponibilitat: !talla ? '' : (dia <= TALLA_RESERVA_FI_ ? 'Reservada' : 'Subjecta a disponibilitat') };
}
function nomDuplicat_(nom) {
  const n = normNom_(nom);
  return participants_().some(function (p) { return normNom_(p.nom) === n || normNom_(p.nomBase) === n; });
}
function autoinscripcio_(r) {
  if (!autoOberta_()) return { ok: false, error: 'Passa per recepció a demanar el teu codi' };
  const d = dadesPersona_(r);
  if (!d.ok) return d;
  if (nomDuplicat_(d.nom)) return { ok: false, error: 'Aquest usuari ja existeix. Entra amb el teu codi.' };
  const cache = CacheService.getScriptCache(), clau = 'alta_' + new Date().toISOString().slice(0, 13);
  const fets = Number(cache.get(clau) || 0);
  if (fets >= 40) return { ok: false, error: 'Massa inscripcions seguides. Passa per recepció a demanar el teu codi.' };
  cache.put(clau, String(fets + 1), 3600);
  const ex = {};
  participants_().forEach(function (p) { ex[p.codi] = true; });
  const codi = nouCodi_(ex);
  sheet_('Participants').appendRow([codi, d.nom, d.cat, new Date().toISOString(), false]);
  altaRegistra_(codi, d.cat, d.soci, d.tarifa, { edat: d.edat, sexe: d.sexe, talla: d.talla, disponibilitat: d.disponibilitat });
  neteja_();   // abans de la talla: la memòria cau ha de veure la persona nova
  if (d.talla) adminTallaGuardar_({ codi: codi, talla: d.talla, estat: ESTATS_TALLA_[0] });
  neteja_();
  // el codi NO es retorna: l'ha de donar recepció (el veuen a l'administració)
  return { ok: true, nom: d.nom };
}

function usuariExisteix_(usuari) {
  const n = normNom_(usuari);
  if (n.length < 2) return { ok: false, error: 'Escriu el teu nom d\'usuari' };
  const hi = participants_().some(function (p) { return normNom_(p.nom) === n || normNom_(p.nomBase) === n; });
  return { ok: true, existeix: hi, autoinscripcio: autoOberta_() };
}

// Comprova usuari + codi (amb bloqueig temporal després de molts intents fallits)
function autentica_(usuari, codi) {
  const n = normNom_(usuari);
  const cache = CacheService.getScriptCache(), clau = 'f_' + n;
  const fallades = Number(cache.get(clau) || 0);
  if (fallades >= 8) return { error: 'Massa intents. Espera uns 15 minuts i torna-ho a provar.' };
  codi = String(codi || '').trim().toUpperCase();
  const p = participants_().filter(function (x) {
    return x.codi === codi && (normNom_(x.nom) === n || normNom_(x.nomBase) === n);
  })[0];
  if (!p) { cache.put(clau, String(fallades + 1), 900); return { error: 'Usuari o codi incorrectes' }; }
  cache.remove(clau);
  if (!p.pagat) return { error: 'La teva inscripció encara no està pagada. Passa per recepció.' };
  return { p: p };
}

function login_(usuari, codi) {
  const st = staffLogin_(usuari, codi);
  if (st) return st.ok ? st : { ok: false, error: st.error };
  const a = autentica_(usuari, codi);
  if (!a.p) return { ok: false, error: a.error };
  codi = a.p.codi;
  const p = a.p;
  return { ok: true, nom: p.nom, cat: p.cat, foto: p.foto, ig: p.ig, fetes: fetes_(codi), obert: obert_() };
}

// entrada en una sola petició: sessió, informació de les vies i classificació
function inici_(r) {
  const st = staffLogin_(r.usuari, r.codi);
  if (st) return st.ok ? st : { ok: false, error: st.error };
  const a = autentica_(r.usuari, r.codi);
  if (!a.p) return { ok: false, error: a.error };
  const p = a.p;
  return {
    ok: true, nom: p.nom, cat: p.cat, foto: p.foto, ig: p.ig, fetes: fetes_(p.codi), obert: obert_(),
    qr: qrObligatori_(), vies: vies_().vies, rank: classificacio_(p.codi), fin: finalPublic_(), avisos: avisosPerCodi_(p.codi), act: activitat_(), repte: repteInfo_(p.codi)
  };
}

/* ---------- avisos de l'organització ---------- */
const fAvisos_ = function () { return fulla2_('Avisos', ['Id', 'Titol', 'Text', 'Data', 'Fixat', 'Esborrat'], [1, 2, 3, 4]); };
function avisosLlista_() {
  return valors_('avs', 'Avisos').slice(1)
    .filter(function (f) { return f[0] && f[5] !== true && f[5] !== 'TRUE'; })
    .map(function (f) { return { id: String(f[0]), titol: String(f[1] || ''), text: String(f[2] || ''), t: String(f[3] || ''), fixat: f[4] === true || f[4] === 'TRUE' }; })
    .sort(function (a, b) { return (b.fixat - a.fixat) || (a.t < b.t ? 1 : a.t > b.t ? -1 : 0); })
    .slice(0, 40);
}
function avisosPart_(r) {
  if (!codiValid_(r.codi)) return { ok: false, error: 'Codi no vàlid' };
  return { ok: true, avisos: avisosPerCodi_(r.codi), act: activitat_(), repte: repteInfo_(r.codi) };
}

/* ---------- alertes personals: «algú t'ha superat» ---------- */
const fAlertes_ = function () { return fulla2_('Alertes', ['Id', 'Codi', 'Data', 'De', 'Titol', 'Text'], [1, 2, 3, 4, 5, 6]); };
function ordreCat_(cat) {
  return (classificacio_('', true).cats[cat] || []).map(function (x) { return x.codi; });
}
// Compara la classificació abans i després d'apuntar una via: qui anava per davant i ara va per darrere rep una alerta
function alertesSuperats_(marcador, cat, abans) {
  try {
    const despres = ordreCat_(cat), iAbans = abans.indexOf(marcador.codi), iDes = despres.indexOf(marcador.codi);
    if (iAbans < 0 || iDes < 0 || iDes >= iAbans) return;
    const superats = abans.slice(iDes, iAbans).filter(function (c) { return despres.indexOf(c) > iDes; });
    if (!superats.length) return;
    // si algú m'havia superat i ara el supero jo, la seva alerta ja no té sentit: s'esborra
    esborraAlertes_(function (f) { return String(f[1]) === marcador.codi && superats.indexOf(String(f[3])) >= 0; });
    const s = fAlertes_(), v = s.getDataRange().getValues(), ara = new Date(), limit = new Date(ara.getTime() - 30 * 60000).toISOString();
    const recents = {};
    v.slice(1).forEach(function (f) { if (String(f[3]) === marcador.codi && String(f[2]) > limit) recents[String(f[1])] = true; });
    superats.forEach(function (c) {
      if (recents[c]) return;   // no repetir l'alerta de la mateixa persona en 30 minuts
      s.appendRow([Utilities.getUuid().slice(0, 8), c, ara.toISOString(), marcador.codi,
        marcador.nom + " t'ha superat", marcador.nom + " t'ha superat a la classificació (" + (CATS[cat] || cat) + "). Ara ets el " + ordinal_(despres.indexOf(c) + 1) + '.']);
    });
  } catch (e) {}
}
// Perfil visible per a la resta de participants: foto, Instagram i vies encadenades
// Insígnies: no afecten la puntuació, només reconeixen fites
function definicioInsignies_() {
  const mitja = Math.ceil(NUM_VIES / 2);
  return [
    { id: 'primera', g: 'vies', nom: 'Primera via', desc: 'Has encadenat la teva primera via de la lliga.' },
    { id: 'v5', g: 'vies', nom: '5 vies', desc: 'Has encadenat 5 vies.' },
    { id: 'v10', g: 'vies', nom: '10 vies', desc: 'Has encadenat 10 vies.' },
    { id: 'mitja', g: 'vies', nom: 'Mitja lliga', desc: 'Has encadenat ' + mitja + ' vies: més de la meitat de la lliga.' },
    { id: 'v20', g: 'vies', nom: '20 vies', desc: 'Has encadenat 20 vies.' },
    { id: 'totes', g: 'vies', nom: 'Totes les vies', desc: 'Has encadenat les ' + NUM_VIES + ' vies de la lliga.' },
    { id: 'finalista', g: 'comp', nom: 'Finalista', desc: 'Ets entre els ' + FINALISTES + ' primers de la teva categoria: ara mateix passaries a la final. Es pot perdre si et superen!' },
    { id: 'lider', g: 'comp', nom: 'Líder', desc: 'Vas primer a la classificació de la teva categoria. Es pot perdre si et superen!' },
    { id: 'pioner', g: 'comp', nom: 'Pioner', desc: 'Has estat la primera persona de tota la lliga en encadenar alguna via.' },
    { id: 'repte', g: 'comp', nom: 'Repte superat', desc: 'Has encadenat la via del repte del dia durant el dia del repte.' },
    { id: 'ratxa3', g: 'const', nom: '3 dies seguits', desc: 'Has encadenat alguna via 3 dies seguits.' },
    { id: 'ratxa7', g: 'const', nom: '7 dies seguits', desc: 'Has encadenat alguna via 7 dies seguits.' },
    { id: 'duelista', g: 'duels', nom: 'Duelista', desc: "Has guanyat un duel: has encadenat una via abans que el teu rival, dins del límit d'intents." },
    { id: 'invicte', g: 'duels', nom: 'Imparable', desc: 'Has guanyat 3 duels.' }
  ];
}
const GRUPS_INS = [
  { g: 'vies', id: 'col_vies', nom: 'Escalador complet', titol: 'Camí de vies' },
  { g: 'comp', id: 'col_comp', nom: 'Esperit de campió', titol: 'Competició' },
  { g: 'duels', id: 'col_duels', nom: 'Rei dels duels', titol: 'Duels' },
  { g: 'const', id: 'col_const', nom: 'Sempre a la paret', titol: 'Constància' }
];
function insigniesDe_(total, pos, pioner, duels, ratxa, repte) {
  const mitja = Math.ceil(NUM_VIES / 2);
  const ok = { primera: total >= 1, v5: total >= 5, v10: total >= 10, mitja: total >= mitja, v20: total >= 20, totes: total >= NUM_VIES,
    finalista: pos > 0 && pos <= FINALISTES && total > 0, lider: pos === 1 && total > 0, pioner: !!pioner, duelista: (duels || 0) > 0, invicte: (duels || 0) >= 3, repte: !!repte, ratxa3: (ratxa || 0) >= 3, ratxa7: (ratxa || 0) >= 7 };
  const base = definicioInsignies_().map(function (b) { return { id: b.id, g: b.g, nom: b.nom, desc: b.desc, ok: !!ok[b.id] }; });
  const out = [], cols = [];
  GRUPS_INS.forEach(function (G) {
    const mem = base.filter(function (b) { return b.g === G.g; }), fets = mem.filter(function (b) { return b.ok; }).length;
    const col = { id: G.id, g: G.g, nom: G.nom, col: true, titol: G.titol, ok: fets === mem.length,
      desc: 'Col·lecció «' + G.titol + '»: ' + (fets === mem.length ? 'les has aconseguit totes!' : 'aconsegueix-ne les ' + mem.length + ' insígnies (' + fets + '/' + mem.length + ').') };
    out.push.apply(out, mem); out.push(col); cols.push(col);
  });
  const tots = cols.filter(function (c) { return c.ok; }).length;
  out.push({ id: 'trofeu', g: 'trofeu', nom: 'Trofeu de la Lliga', trofeu: true, ok: tots === cols.length,
    desc: tots === cols.length ? 'Has completat les ' + cols.length + ' col·leccions. Ets una llegenda de la Lliga de la Placa!' : 'Completa les ' + cols.length + ' col·leccions (' + tots + '/' + cols.length + ') per guanyar el trofeu.' });
  return out;
}
/* ---------- duels: reptar algú a una via amb un límit d'intents ---------- */
const FDUELS = ['Id', 'Reptador', 'Rival', 'Via', 'Limit', 'Estat', 'Data', 'Acceptat', 'FallitsReptador', 'FallitsRival', 'Guanyador', 'DataFi'];
const fDuels_ = function () { return fulla2_('Duels', FDUELS, [1, 2, 3]); };
// brut = true: llegeix el full de debò (cal quan després s'escriu en una fila concreta)
function duels_(brut) {
  const v = brut ? (function () { const s = SpreadsheetApp.getActive().getSheetByName('Duels'); return s ? s.getDataRange().getValues() : []; })() : valors_('duel', 'Duels');
  return v.slice(1).map(function (f, i) {
    return { fila: i + 2, id: String(f[0]), rep: String(f[1]), riv: String(f[2]), via: Number(f[3]), limit: Number(f[4]) || 3, estat: String(f[5]),
      data: String(f[6]), acc: String(f[7]), fr: Number(f[8]) || 0, fv: Number(f[9]) || 0, guanyador: String(f[10] || ''), fi: String(f[11] || '') };
  }).filter(function (d) { return d.id; });
}
function duelsGuanyats_(codi) { return duels_().filter(function (d) { return d.estat === 'acabat' && d.guanyador === codi; }).length; }
function nomPerCodi_(codi) { const p = participants_().filter(function (x) { return x.codi === codi; })[0]; return p ? p.nom : 'Algú'; }
function alertaDuel_(codi, id, titol, text) {
  fAlertes_().appendRow([Utilities.getUuid().slice(0, 8), codi, new Date().toISOString(), 'D:' + id, titol, text]);
}
function duelAcaba_(d, guanyador) {
  const s = fDuels_();
  s.getRange(d.fila, 6).setValue('acabat'); s.getRange(d.fila, 11).setValue(guanyador); s.getRange(d.fila, 12).setValue(new Date().toISOString());
  const a = nomPerCodi_(d.rep), b = nomPerCodi_(d.riv);
  if (guanyador) {
    const perd = guanyador === d.rep ? d.riv : d.rep, nGuan = nomPerCodi_(guanyador), nPerd = nomPerCodi_(perd);
    alertaDuel_(guanyador, d.id, '🏆 Has guanyat el duel!', 'Has encadenat la via ' + d.via + ' abans que ' + nPerd + '. Has aconseguit la insígnia Duelista.');
    alertaDuel_(perd, d.id, '⚔️ Has perdut el duel', nGuan + ' ha encadenat la via ' + d.via + ' abans que tu. Hi haurà revenja!');
  } else {
    alertaDuel_(d.rep, d.id, '⚔️ Duel sense guanyador', 'Cap dels dos ha encadenat la via ' + d.via + ' dins del límit.');
    alertaDuel_(d.riv, d.id, '⚔️ Duel sense guanyador', 'Cap dels dos ha encadenat la via ' + d.via + ' dins del límit.');
  }
}
// en encadenar una via: si hi ha un duel actiu per aquesta via i encara tens intents, el guanyes
function duelsAlMarcar_(p, via) {
  try {
    duels_(true).filter(function (d) { return d.estat === 'actiu' && d.via === via && (d.rep === p.codi || d.riv === p.codi); }).forEach(function (d) {
      const mev = d.rep === p.codi ? d.fr : d.fv;
      if (mev < d.limit) duelAcaba_(d, p.codi);
    });
  } catch (e) {}
}
function duelCrear_(r) {
  const me = codiValid_(r.codi);
  if (!me) return { ok: false, error: 'Codi no vàlid' };
  const rv = trobaPart_(r.nom);
  if (!rv) return { ok: false, error: 'Participant inexistent' };
  if (rv.codi === me.codi) return { ok: false, error: 'No et pots reptar a tu mateix' };
  const via = Number(r.via), limit = Math.round(Number(r.limit));
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  if (!(limit >= 1 && limit <= 20)) return { ok: false, error: "El límit d'intents ha de ser entre 1 i 20" };
  const info = vies_().vies[via];
  if (!info || info.eq !== true) return { ok: false, error: 'Aquesta via encara no està equipada' };
  const f1 = fetes_(me.codi), f2 = fetes_(rv.codi);
  if (f1.indexOf(via) >= 0) return { ok: false, error: 'Tu ja has encadenat aquesta via' };
  if (f2.indexOf(via) >= 0) return { ok: false, error: rv.nom + ' ja ha encadenat aquesta via' };
  const oberts = duels_(true).filter(function (d) { return (d.estat === 'pendent' || d.estat === 'actiu'); });
  if (oberts.some(function (d) { return d.via === via && ((d.rep === me.codi && d.riv === rv.codi) || (d.rep === rv.codi && d.riv === me.codi)); })) return { ok: false, error: 'Ja teniu un duel obert en aquesta via' };
  if (oberts.filter(function (d) { return d.rep === me.codi || d.riv === me.codi; }).length >= 5) return { ok: false, error: 'Ja tens 5 duels oberts' };
  const id = Utilities.getUuid().slice(0, 8);
  fDuels_().appendRow([id, me.codi, rv.codi, via, limit, 'pendent', new Date().toISOString(), '', 0, 0, '', '']);
  const nv = (info && info.nom) ? ' («' + info.nom + '»)' : '';
  alertaDuel_(rv.codi, id, '⚔️ ' + me.nom + ' et repta a un duel', 'Via ' + via + nv + ', màxim ' + limit + (limit === 1 ? ' intent' : ' intents') + '. Qui l\'encadeni abans guanya. Accepta o rebutja des de Perfil → Duels.');
  neteja_();
  return { ok: true, id: id };
}
function duelRespon_(r) {
  const me = codiValid_(r.codi);
  if (!me) return { ok: false, error: 'Codi no vàlid' };
  const d = duels_(true).filter(function (x) { return x.id === String(r.id); })[0];
  if (!d) return { ok: false, error: 'Duel inexistent' };
  const s = fDuels_();
  if (r.accio === 'cancela') {
    if (d.rep !== me.codi || d.estat !== 'pendent') return { ok: false, error: 'No es pot cancel·lar' };
    s.getRange(d.fila, 6).setValue('cancelat'); return { ok: true };
  }
  if (d.riv !== me.codi || d.estat !== 'pendent') return { ok: false, error: 'Aquest duel ja no espera resposta' };
  if (r.accepta) {
    if (fetes_(d.rep).indexOf(d.via) >= 0 || fetes_(d.riv).indexOf(d.via) >= 0) { s.getRange(d.fila, 6).setValue('cancelat'); return { ok: false, error: 'Algú ja ha encadenat aquesta via: el duel s\'ha cancel·lat' }; }
    s.getRange(d.fila, 6).setValue('actiu'); s.getRange(d.fila, 8).setValue(new Date().toISOString());
    alertaDuel_(d.rep, d.id, '⚔️ ' + me.nom + ' ha acceptat el duel', 'Via ' + d.via + ', màxim ' + d.limit + ' intents. Que comenci!');
  } else {
    s.getRange(d.fila, 6).setValue('rebutjat');
    alertaDuel_(d.rep, d.id, '⚔️ ' + me.nom + ' ha rebutjat el duel', 'Potser una altra vegada.');
  }
  neteja_();
  return { ok: true };
}
// un intent fallit: es compta per al límit
function duelIntent_(r) {
  const me = codiValid_(r.codi);
  if (!me) return { ok: false, error: 'Codi no vàlid' };
  const d = duels_(true).filter(function (x) { return x.id === String(r.id); })[0];
  if (!d || d.estat !== 'actiu' || (d.rep !== me.codi && d.riv !== me.codi)) return { ok: false, error: 'Duel no actiu' };
  const sou = d.rep === me.codi, col = sou ? 9 : 10, ara = sou ? d.fr : d.fv;
  if (ara >= d.limit) return { ok: false, error: 'Ja has gastat tots els intents' };
  if (fetes_(me.codi).indexOf(d.via) >= 0) return { ok: false, error: 'Ja has encadenat aquesta via' };
  const s = fDuels_(); s.getRange(d.fila, col).setValue(ara + 1);
  const fr = sou ? ara + 1 : d.fr, fv = sou ? d.fv : ara + 1;
  if (fr >= d.limit && fv >= d.limit) duelAcaba_(Object.assign({}, d, { fr: fr, fv: fv }), '');
  neteja_();
  return { ok: true };
}
function duelLlista_(r) {
  const me = codiValid_(r.codi);
  if (!me) return { ok: false, error: 'Codi no vàlid' };
  const iv = vies_().vies;
  const l = duels_().filter(function (d) { return d.rep === me.codi || d.riv === me.codi; }).map(function (d) {
    const sou = d.rep === me.codi, altre = sou ? d.riv : d.rep;
    return { id: d.id, estat: d.estat, via: d.via, viaNom: (iv[d.via] && iv[d.via].nom) || '', limit: d.limit, repto: sou, rival: nomPerCodi_(altre),
      meus: sou ? d.fr : d.fv, seus: sou ? d.fv : d.fr, guanya: d.estat === 'acabat' ? (d.guanyador === me.codi ? 'jo' : (d.guanyador ? 'ell' : 'cap')) : '', data: d.data };
  }).filter(function (d) { return d.estat === 'pendent' || d.estat === 'actiu' || d.estat === 'acabat'; })
    .sort(function (a, b) { return a.data < b.data ? 1 : -1; }).slice(0, 30);
  return { ok: true, duels: l };
}
/* ---------- ratxa, repte de la setmana, activitat, comentaris, números i exportació ---------- */
function dia_(iso) { return Utilities.formatDate(new Date(iso), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function ratxaMillor_(codi) {
  const dies = {};
  registres_().forEach(function (g) { if (g.codi === codi) dies[dia_(g.t)] = true; });
  const l = Object.keys(dies).map(function (d) { return Math.round(Date.parse(d + 'T00:00:00Z') / 86400000); }).sort(function (a, b) { return a - b; });
  let millor = 0, cur = 0;
  l.forEach(function (n, i) { cur = (i > 0 && n === l[i - 1] + 1) ? cur + 1 : 1; if (cur > millor) millor = cur; });
  return millor;
}
const fReptes_ = function () { return fulla2_('Reptes', ['Id', 'Via', 'Inici', 'Fi', 'Titol'], [1, 3, 4]); };
function reptes_() {
  return valors_('rep', 'Reptes').slice(1).filter(function (f) { return f[0]; })
    .map(function (f, i) { return { fila: i + 2, id: String(f[0]), via: Number(f[1]), inici: String(f[2]), fi: String(f[3]), titol: String(f[4] || '') }; });
}
function repteVigent_() {
  const ara = new Date().toISOString();
  const l = reptes_().filter(function (x) { return x.inici <= ara && x.fi > ara; }).sort(function (a, b) { return a.inici < b.inici ? 1 : -1; });
  return l[0] || null;
}
function repteSuperat_(codi) {
  const rs = reptes_(); if (!rs.length) return false;
  return registres_().some(function (g) { return g.codi === codi && rs.some(function (x) { return x.via === g.via && g.t >= x.inici && g.t <= x.fi; }); });
}
function repteInfo_(codi) {
  const x = repteVigent_(); if (!x) return null;
  const iv = vies_().vies, ps = participants_(), noms = {};
  ps.forEach(function (p) { noms[p.codi] = p.nom; });
  const primers = registres_().filter(function (g) { return g.via === x.via && g.t >= x.inici && g.t <= x.fi; })
    .sort(function (a, b) { return a.t < b.t ? -1 : 1; });
  return { id: x.id, via: x.via, nom: (iv[x.via] && iv[x.via].nom) || '', titol: x.titol, fi: x.fi,
    superat: !!codi && primers.some(function (g) { return g.codi === codi; }),
    total: primers.length, primer: primers.length ? (noms[primers[0].codi] || '') : '' };
}
// reptes diaris: cada repte dura un dia (de 00:00 a 23:59) i se'n poden programar de futurs
function reptesLlista_() {
  const iv = vies_().vies, ara = new Date().toISOString();
  return reptes_().filter(function (x) { return x.fi > ara; }).sort(function (a, b) { return a.inici < b.inici ? -1 : 1; })
    .map(function (x) { return { id: x.id, via: x.via, nom: (iv[x.via] && iv[x.via].nom) || '', titol: x.titol, inici: x.inici, fi: x.fi }; });
}
function adminRepte_(r) {
  const s = fReptes_();
  if (r.llista) return { ok: true, reptes: reptesLlista_() };
  if (r.esborra) {
    const v = s.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(r.esborra)) s.deleteRow(i + 1);
    neteja_(); return { ok: true, reptes: reptesLlista_() };
  }
  const via = Number(r.via), ini = new Date(r.inici), fi = new Date(r.fi);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  if (isNaN(ini.getTime()) || isNaN(fi.getTime()) || fi <= ini) return { ok: false, error: 'Dia no vàlid' };
  if (fi <= new Date()) return { ok: false, error: 'Aquest dia ja ha passat' };
  // només un repte per dia: se substitueix el que hi hagués
  const v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][2]) < fi.toISOString() && String(v[i][3]) > ini.toISOString()) s.deleteRow(i + 1);
  const titol = netejaText_(r.titol, 80), tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  s.appendRow([Utilities.getUuid().slice(0, 8), via, ini.toISOString(), fi.toISOString(), titol]);
  const iv = vies_().vies, nom = (iv[via] && iv[via].nom) ? ' («' + iv[via].nom + '»)' : '';
  const dia = Utilities.formatDate(ini, tz, 'dd/MM/yyyy');
  fAvisos_().appendRow([Utilities.getUuid().slice(0, 8), '🎯 Repte del dia ' + dia + ': via ' + via,
    'Qui encadeni la via ' + via + nom + ' el dia ' + dia + ' aconsegueix la insígnia «Repte superat».' + (titol ? ' ' + titol : ''), new Date().toISOString(), false, false]);
  neteja_();
  return { ok: true, reptes: reptesLlista_() };
}
// darreres vies encadenades (per als avisos «en directe» i la pantalla gran)
function activitat_() {
  const noms = {}; participants_().forEach(function (p) { if (p.pagat) noms[p.codi] = p.nom; });
  const limit = new Date(Date.now() - 6 * 3600000).toISOString();
  return registres_().filter(function (g) { return g.t > limit && noms[g.codi]; })
    .sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 8)
    .map(function (g) { return { nom: noms[g.codi], via: g.via, t: g.t }; });
}
// insígnies guanyades dels finalistes de cada categoria, per a la pantalla gran
function tvTopIns_() {
  const q = classificacio_('', true), out = {};
  const primers = {};
  registres_().forEach(function (g) { if (!primers[g.via] || g.t < primers[g.via].t) primers[g.via] = { t: g.t, codi: g.codi }; });
  Object.keys(q.cats).forEach(function (k) {
    out[k] = (q.cats[k] || []).slice(0, FINALISTES).map(function (x) {
      const pioner = Object.keys(primers).some(function (v) { return primers[v].codi === x.codi; });
      const ins = insigniesDe_(x.vies, x.pos, pioner, duelsGuanyats_(x.codi), ratxaMillor_(x.codi), repteSuperat_(x.codi));
      return { nom: x.nom, ins: ins.filter(function (b) { return b.ok; }).map(function (b) { return { id: b.id, nom: b.nom, col: !!b.col, trofeu: !!b.trofeu }; }) };
    });
  });
  return out;
}
// totes les vies encadenades des de mitjanit (hora de Madrid), per a la pantalla gran
function activitatAvui_() {
  const noms = {}; participants_().forEach(function (p) { if (p.pagat) noms[p.codi] = p.nom; });
  // hora de Madrid sense dependre del format de dates: horari d'estiu UE (últim diumenge de març a l'últim d'octubre)
  const ara = Date.now(), y = new Date(ara).getUTCFullYear();
  const ultimDiumenge = function (m) { const d = new Date(Date.UTC(y, m + 1, 0, 1)); return Date.UTC(y, m, d.getUTCDate() - d.getUTCDay(), 1); };
  const estiu = ara >= ultimDiumenge(2) && ara < ultimDiumenge(9);
  const off = estiu ? 2 : 1;
  const dia = new Date(ara + off * 3600000).toISOString().slice(0, 10);
  const inici = new Date(Date.parse(dia + 'T00:00:00Z') - off * 3600000).toISOString();
  // posició actual de cada participant a la seva categoria (per al missatge de la pantalla gran)
  const posi = {};
  const q = classificacio_('', true);
  Object.keys(q.cats).forEach(function (k) { (q.cats[k] || []).forEach(function (x) { posi[x.codi] = { cat: k, pos: x.pos }; }); });
  return registres_().filter(function (g) { return g.t >= inici && noms[g.codi]; })
    .sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 300)
    .map(function (g) { const pp = posi[g.codi] || {}; return { nom: noms[g.codi], via: g.via, t: g.t, cat: pp.cat || '', pos: pp.pos || 0 }; });
}
// vies encadenades avui (pestanya «Vies d'avui»): lectura pública, només amb codi vàlid. Inclou la foto de perfil de qui l'ha encadenada.
function avuiPublic_(r) {
  if (!codiValid_(r.codi)) return { ok: false, error: 'Codi no vàlid' };
  const pf = perfils_(), codiPer = {};
  participants_().forEach(function (p) { if (p.pagat) codiPer[p.nom] = p.codi; });
  return { ok: true, vies: activitatAvui_().map(function (x) {
    const f = pf[codiPer[x.nom] || ''] || {};
    return { nom: x.nom, via: x.via, t: x.t, cat: x.cat, foto: f.foto || '' };
  }) };
}
const fComent_ = function () { return fulla2_('Comentaris', ['Id', 'Via', 'Codi', 'Data', 'Text'], [1, 3, 5]); };
function comentarisDe_(via) {
  return valors_('com', 'Comentaris').slice(1).filter(function (f) { return f[0] && (via === undefined || Number(f[1]) === via); })
    .map(function (f) { return { id: String(f[0]), via: Number(f[1]), codi: String(f[2]), t: String(f[3]), text: String(f[4] || '') }; });
}
function comentaris_(r) {
  const me = codiValid_(r.codi); if (!me) return { ok: false, error: 'Codi no vàlid' };
  const noms = {}; participants_().forEach(function (p) { noms[p.codi] = p.nom; });
  const l = comentarisDe_(Number(r.via)).sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 30)
    .map(function (c) { return { id: c.id, nom: noms[c.codi] || 'Algú', text: c.text, t: c.t, meu: c.codi === me.codi }; });
  return { ok: true, comentaris: l };
}
function comentariAfegir_(r) {
  const me = codiValid_(r.codi); if (!me) return { ok: false, error: 'Codi no vàlid' };
  const via = Number(r.via), text = netejaText_(r.text, 140);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  if (text.length < 2) return { ok: false, error: 'Escriu un comentari' };
  const meus = comentarisDe_().filter(function (c) { return c.codi === me.codi; });
  const ultim = meus.map(function (c) { return c.t; }).sort().pop();
  if (ultim && Date.now() - new Date(ultim).getTime() < 15000) return { ok: false, error: 'Espera uns segons abans de tornar a comentar' };
  if (meus.filter(function (c) { return c.via === via; }).length >= 10) return { ok: false, error: 'Ja has fet 10 comentaris en aquesta via' };
  fComent_().appendRow([Utilities.getUuid().slice(0, 8), via, me.codi, new Date().toISOString(), text]);
  return comentaris_(r);
}
function comentariEsborrar_(r) {
  const me = codiValid_(r.codi); if (!me) return { ok: false, error: 'Codi no vàlid' };
  const s = fComent_(), v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(r.id) && String(v[i][2]) === me.codi) s.deleteRow(i + 1);
  return comentaris_(r);
}
function adminComentaris_() {
  const noms = {}; participants_().forEach(function (p) { noms[p.codi] = p.nom; });
  return { ok: true, comentaris: comentarisDe_().sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 60)
    .map(function (c) { return { id: c.id, via: c.via, nom: noms[c.codi] || 'Algú', text: c.text, t: c.t }; }) };
}
function adminComentariEsborrar_(r) {
  const s = fComent_(), v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(r.id)) s.deleteRow(i + 1);
  return adminComentaris_();
}
function adminNumeros_() {
  const ps = participants_(), rs = registres_(), avui = dia_(new Date().toISOString()), dia24 = new Date(Date.now() - 86400000).toISOString();
  const pagats = ps.filter(function (p) { return p.pagat; });
  const perCat = {}; Object.keys(CATS).forEach(function (k) { perCat[k] = 0; });
  pagats.forEach(function (p) { if (perCat[p.cat] !== undefined) perCat[p.cat]++; });
  const perVia = []; for (let v = 1; v <= NUM_VIES; v++) perVia.push({ via: v, n: 0 });
  const unic = {}, totesPer = {}, actius = {}; let avuiN = 0;
  rs.forEach(function (g) {
    const k = g.codi + '_' + g.via; if (!unic[k]) { unic[k] = true; if (perVia[g.via - 1]) perVia[g.via - 1].n++; totesPer[g.codi] = (totesPer[g.codi] || 0) + 1; }
    if (dia_(g.t) === avui) avuiN++; if (g.t > dia24) actius[g.codi] = true;
  });
  const iv = vies_().vies; perVia.forEach(function (x) { x.nom = (iv[x.via] && iv[x.via].nom) || ''; });
  const ordre = perVia.slice().sort(function (a, b) { return b.n - a.n; });
  const d = duels_();
  return { ok: true, participants: pagats.length, pendents: ps.length - pagats.length, perCat: perCat, encadenades: Object.keys(unic).length, avui: avuiN,
    actius24: Object.keys(actius).length, completats: Object.keys(totesPer).filter(function (c) { return totesPer[c] >= NUM_VIES; }).length,
    mesFetes: ordre.slice(0, 3), menysFetes: ordre.slice(-3).reverse(), duels: { oberts: d.filter(function (x) { return x.estat === 'actiu' || x.estat === 'pendent'; }).length, acabats: d.filter(function (x) { return x.estat === 'acabat'; }).length },
    comentaris: comentarisDe_().length, num: NUM_VIES, cats: CATS };
}
function adminExport_(r) {
  const noms = {}, cats = {}; participants_().forEach(function (p) { noms[p.codi] = p.nom; cats[p.codi] = p.cat; });
  if (r.que === 'registres') {
    return { ok: true, nom: 'registres', cols: ['Data', 'Participant', 'Categoria', 'Via'],
      rows: registres_().sort(function (a, b) { return a.t < b.t ? -1 : 1; }).map(function (g) { return [g.t, noms[g.codi] || g.codi, CATS[cats[g.codi]] || cats[g.codi] || '', g.via]; }) };
  }
  if (r.que === 'duels') {
    return { ok: true, nom: 'duels', cols: ['Data', 'Reptador', 'Rival', 'Via', 'Límit intents', 'Estat', 'Guanyador'],
      rows: duels_().map(function (d) { return [d.data, noms[d.rep] || d.rep, noms[d.riv] || d.riv, d.via, d.limit, d.estat, d.guanyador ? (noms[d.guanyador] || d.guanyador) : '']; }) };
  }
  const c = classificacio_('', true).cats, rows = [];
  Object.keys(c).forEach(function (k) { c[k].forEach(function (x) { rows.push([CATS[k] || k, x.pos, x.nom, x.vies, x.hora || '']); }); });
  return { ok: true, nom: 'classificacio', cols: ['Categoria', 'Posició', 'Participant', 'Vies', 'Última via'], rows: rows };
}

function trobaPart_(nom) {
  const n = normNom_(nom);
  return participants_().filter(function (x) { return x.pagat && (normNom_(x.nom) === n || normNom_(x.nomBase) === n); })[0];
}
// reacció (🔥 o 👏) al perfil d'algú: només li arriba com a alerta personal
function reaccioPerfil_(r) {
  const me = codiValid_(r.codi);
  if (!me) return { ok: false, error: 'Codi no vàlid' };
  const tipus = r.tipus === 'aplaudiment' ? 'aplaudiment' : (r.tipus === 'foc' ? 'foc' : '');
  if (!tipus) return { ok: false, error: 'Reacció no vàlida' };
  const p = trobaPart_(r.nom);
  if (!p) return { ok: false, error: 'Participant inexistent' };
  if (p.codi === me.codi) return { ok: false, error: 'No et pots reaccionar a tu mateix' };
  const s = fAlertes_(), v = s.getDataRange().getValues(), ara = new Date(), limit = new Date(ara.getTime() - 86400000).toISOString();
  const de = 'R' + tipus[0] + ':' + me.codi;
  const repetida = v.slice(1).some(function (f) { return String(f[1]) === p.codi && String(f[3]) === de && String(f[2]) > limit; });
  if (!repetida) {
    s.appendRow([Utilities.getUuid().slice(0, 8), p.codi, ara.toISOString(), de,
      (tipus === 'foc' ? '🔥 ' : '👏 ') + me.nom + (tipus === 'foc' ? " t'ha enviat un foc" : " t'aplaudeix"),
      tipus === 'foc' ? 'Vas molt fort! Ànims!' : 'Bona feina amb les vies!']);
    neteja_();
  }
  return { ok: true, repetida: repetida };
}
const fRivals_ = function () { return fulla2_('Rivals', ['Codi', 'Rival'], [1, 2]); };
// rival d'un participant (un de sol). Amb r.nom (o buit per treure'l) el desa; sempre torna el rival actual
function rival_(r) {
  const me = codiValid_(r.codi);
  if (!me) return { ok: false, error: 'Codi no vàlid' };
  const s = fRivals_(), v = s.getDataRange().getValues();
  let fila = 0, actual = '';
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).toUpperCase() === me.codi) { fila = i + 1; actual = String(v[i][1] || ''); }
  if (r.nom !== undefined) {
    let nou = '';
    if (String(r.nom).trim()) {
      const p = trobaPart_(r.nom);
      if (!p) return { ok: false, error: 'Participant inexistent' };
      if (p.codi === me.codi) return { ok: false, error: 'No et pots marcar a tu mateix' };
      nou = p.nom;
    }
    if (fila) { if (nou) s.getRange(fila, 2).setValue(nou); else s.deleteRow(fila); } else if (nou) s.appendRow([me.codi, nou]);
    actual = nou;
  }
  return { ok: true, rival: actual };
}
function perfilPublic_(r) {
  if (!codiValid_(r.codi)) return { ok: false, error: 'Codi no vàlid' };
  const n = normNom_(r.nom);
  const p = participants_().filter(function (x) { return x.pagat && (normNom_(x.nom) === n || normNom_(x.nomBase) === n); })[0];
  if (!p) return { ok: false, error: 'Participant inexistent' };
  const prim = {};
  registres_().forEach(function (g) { if (g.codi === p.codi && (!prim[g.via] || g.t < prim[g.via])) prim[g.via] = g.t; });
  const iv = vies_().vies;
  const vies = Object.keys(prim).map(Number).map(function (v) { return { via: v, nom: (iv[v] && iv[v].nom) || '', t: prim[v] }; })
    .sort(function (a, b) { return a.t < b.t ? 1 : -1; });
  const llista = classificacio_('').cats[p.cat] || [];
  let pos = 0; llista.forEach(function (x) { if (x.nom === p.nom) pos = x.pos; });
  // pioner: ha estat el primer de tota la lliga en encadenar alguna via
  const primers = {};
  registres_().forEach(function (g) { if (!primers[g.via] || g.t < primers[g.via].t) primers[g.via] = { t: g.t, codi: g.codi }; });
  const pioner = Object.keys(primers).some(function (v) { return primers[v].codi === p.codi; });
  let primera = '', darrera = '';
  vies.forEach(function (v) { if (!primera || v.t < primera) primera = v.t; if (!darrera || v.t > darrera) darrera = v.t; });
  const duelsJugats = duels_().filter(function (d) { return d.estat === 'acabat' && (d.rep === p.codi || d.riv === p.codi); }).length;
  return { ok: true, nom: p.nom, cat: p.cat, foto: p.foto, ig: p.ig, pos: pos, total: vies.length, num: NUM_VIES, vies: vies,
           duels: duelsJugats, duelsG: duelsGuanyats_(p.codi),
           primera: primera, darrera: darrera, insignies: insigniesDe_(vies.length, pos, pioner, duelsGuanyats_(p.codi), ratxaMillor_(p.codi), repteSuperat_(p.codi)), ratxa: ratxaMillor_(p.codi) };
}
function ordinal_(n) { return n + (n === 1 ? 'r' : n === 2 ? 'n' : n === 3 ? 'r' : n === 4 ? 't' : 'è'); }
function esborraAlertes_(coincideix) {
  const s = SpreadsheetApp.getActive().getSheetByName('Alertes');
  if (!s) return;
  const v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (coincideix(v[i])) s.deleteRow(i + 1);
}
const fOcults_ = function () { return fulla2_('Ocults', ['Codi', 'Id'], [1, 2]); };
function ocults_(codi) {
  const o = {};
  valors_('ocu', 'Ocults').slice(1).forEach(function (f) { if (String(f[0]).toUpperCase() === codi) o[String(f[1])] = true; });
  return o;
}
// avisos de la lliga (sense els que aquest participant ha esborrat) + les seves alertes personals
function avisosPerCodi_(codi) {
  codi = String(codi || '').trim().toUpperCase();
  const oc = ocults_(codi);
  return avisosAuto_().filter(function (a) { return !oc[a.id]; })
    .concat(avisosLlista_().filter(function (a) { return a.fixat || !oc[a.id]; })).concat(alertesPart_(codi));
}
// avís automàtic: els darrers 7 dies abans del tancament (data «fi» de Config)
function avisosAuto_() {
  try {
    const fi = cfg_().fi; if (!fi) return [];
    const ara = new Date(), f = new Date(fi);
    if (isNaN(f.getTime()) || f <= ara) return [];
    const dies = Math.ceil((f - ara) / 86400000);
    if (dies > 7) return [];
    const titol = dies <= 1 ? '⏳ Últim dia per apuntar vies' : '⏳ Falten ' + dies + ' dies per al tancament';
    return [{ id: 'auto_tanca_' + dies, titol: titol, text: 'La lliga es tanca el ' + Utilities.formatDate(f, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'dd/MM/yyyy HH:mm') + '. Encadena les vies que et falten!',
      t: ara.toISOString().slice(0, 10) + 'T00:00:00.000Z', fixat: false, personal: false }];
  } catch (e) { return []; }
}
// un participant esborra un avís seu: alertes personals o avisos no importants (els fixats, mai)
function avisOcultar_(r) {
  const p = codiValid_(r.codi);
  if (!p) return { ok: false, error: 'Codi no vàlid' };
  const id = String(r.id || '');
  if (id.indexOf('al_') === 0) {
    const real = id.slice(3);
    esborraAlertes_(function (f) { return String(f[0]) === real && String(f[1]).toUpperCase() === p.codi; });
    return { ok: true };
  }
  if (id.indexOf('auto_') === 0) { if (!ocults_(p.codi)[id]) fOcults_().appendRow([p.codi, id]); return { ok: true }; }
  const a = avisosLlista_().filter(function (x) { return x.id === id; })[0];
  if (!a) return { ok: true };
  if (a.fixat) return { ok: false, error: 'Els avisos importants no es poden esborrar' };
  if (!ocults_(p.codi)[id]) fOcults_().appendRow([p.codi, id]);
  return { ok: true };
}
function alertesPart_(codi) {
  return valors_('ale', 'Alertes').slice(1)
    .filter(function (f) { return String(f[1]).toUpperCase() === codi; })
    .map(function (f) { return { id: 'al_' + String(f[0]), titol: String(f[4] || ''), text: String(f[5] || ''), t: String(f[2] || ''), fixat: false, personal: true }; })
    .sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 15);
}
function adminAvisGuardar_(r) {
  const titol = netejaText_(r.titol, 80), text = netejaText_(r.text, 600);
  if (titol.length < 2) return { ok: false, error: 'Escriu un títol' };
  const s = fAvisos_(), v = s.getDataRange().getValues();
  const id = String(r.id || '');
  if (id) {
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === id) { s.getRange(i + 1, 2, 1, 3).setValues([[titol, text, v[i][3]]]); s.getRange(i + 1, 5).setValue(!!r.fixat); return { ok: true, avisos: avisosLlista_() }; }
    }
    return { ok: false, error: 'Avís inexistent' };
  }
  s.appendRow([Utilities.getUuid().slice(0, 8), titol, text, new Date().toISOString(), !!r.fixat, false]);
  return { ok: true, avisos: avisosLlista_() };
}
function adminAvisEsborrar_(r) {
  const s = fAvisos_(), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(r.id)) s.getRange(i + 1, 6).setValue(true);
  return { ok: true, avisos: avisosLlista_() };
}

function marcar_(r) {
  const a = autentica_(r.usuari, r.codi);
  if (!a.p) return { ok: false, error: a.error };
  const codi = a.p.codi;
  const via = Number(r.via);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  if (r.k) {
    if (String(r.k) !== token_(via)) return { ok: false, error: 'QR no vàlid' };
  } else if (qrObligatori_()) {
    return { ok: false, error: 'Cal escanejar el QR de la via per apuntar-la' };
  }
  if (!obert_()) return { ok: false, error: 'Les classificatòries no estan obertes' };
  const infoV = vies_().vies[via];
  if (!infoV || infoV.eq !== true) return { ok: false, error: 'Aquesta via encara no està equipada' };
  let fetes = fetes_(codi);
  if (fetes.indexOf(via) >= 0) return { ok: true, repetida: true, fetes: fetes };
  const ordreAbans = ordreCat_(a.p.cat);
  sheet_('Registres').appendRow([new Date().toISOString(), codi, via, false]);
  neteja_(['reg']);
  alertesSuperats_(a.p, a.p.cat, ordreAbans);
  duelsAlMarcar_(a.p, via);
  fetes.push(via);
  return { ok: true, fetes: fetes.sort(function (a, b) { return a - b; }) };
}

function anular_(r) {
  const a = autentica_(r.usuari, r.codi);
  if (!a.p) return { ok: false, error: a.error };
  const codi = a.p.codi;
  const via = Number(r.via);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  if (!obert_()) return { ok: false, error: 'Les classificatòries no estan obertes' };
  const s = sheet_('Registres');
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][1]) === codi && Number(v[i][2]) === via) {
      s.getRange(i + 1, 4).setValue(true);
    }
  }
  neteja_(['reg']);
  return { ok: true, fetes: fetes_(codi) };
}

function classificacio_(codiJo, intern) {
  codiJo = String(codiJo || '').trim().toUpperCase();
  const ps = participants_(), rs = registres_();
  const per = {};
  ps.forEach(function (p) { if (p.pagat) per[p.codi] = { p: p, vies: {}, ultima: '' }; });
  rs.forEach(function (r) {
    const x = per[r.codi];
    if (!x) return;
    x.vies[r.via] = true;
    // moment en què va arribar al total actual (desempat: qui hi arriba abans)
    if (r.t > x.ultima) x.ultima = r.t;
  });
  const cats = {};
  Object.keys(CATS).forEach(function (k) { cats[k] = []; });
  Object.keys(per).forEach(function (c) {
    const x = per[c];
    if (!cats[x.p.cat]) return;
    cats[x.p.cat].push({
      nom: x.p.nom, ig: x.p.ig, foto: x.p.foto, vies: Object.keys(x.vies).length,
      hora: x.ultima, jo: c === codiJo, codi: intern ? c : undefined
    });
  });
  Object.keys(cats).forEach(function (k) {
    cats[k].sort(function (a, b) {
      if (b.vies !== a.vies) return b.vies - a.vies;
      return a.hora < b.hora ? -1 : a.hora > b.hora ? 1 : 0;
    });
    cats[k].forEach(function (x, i) { x.pos = i + 1; });
  });
  return { ok: true, obert: obert_(), finalistes: FINALISTES, cats: cats };
}

/* ---------- organització ---------- */

function adminParticipants_() {
  const rs = registres_();
  const n = {};
  const seen = {};
  const sm = samMapa_();
  rs.forEach(function (r) {
    const k = r.codi + '_' + r.via;
    if (!seen[k]) { seen[k] = true; n[r.codi] = (n[r.codi] || 0) + 1; }
  });
  return {
    ok: true,
    llista: participants_().map(function (p) {
      return { codi: p.codi, nom: p.nom, cat: p.cat, pagat: p.pagat, vies: n[p.codi] || 0,
               fetes: fetes_(p.codi), foto: p.foto || '', ig: p.ig || '', ratxa: ratxaMillor_(p.codi),
               talla: (sm[p.codi] || {}).talla || '', estat: (sm[p.codi] || {}).estat || ESTATS_TALLA_[0], anul: !!(sm[p.codi] || {}).anul };
    })
  };
}

function nouCodi_(existents) {
  const alf = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let c;
  do {
    c = '';
    for (let i = 0; i < 5; i++) c += alf.charAt(Math.floor(Math.random() * alf.length));
  } while (existents[c]);
  return c;
}

function adminCrear_(r) {
  const d = dadesPersona_(r);
  if (!d.ok) return d;
  if (nomDuplicat_(d.nom)) return { ok: false, error: 'Aquest usuari ja existeix' };
  const cobrat = !!r.cobrat;   // si és true, es registra el cobrament de la tarifa (un sol cop)
  const ex = {};
  participants_().forEach(function (p) { ex[p.codi] = true; });
  const codi = nouCodi_(ex);
  sheet_('Participants').appendRow([codi, d.nom, d.cat, new Date().toISOString(), cobrat]);
  altaRegistra_(codi, d.cat, d.soci, d.tarifa, { edat: d.edat, sexe: d.sexe, talla: d.talla, disponibilitat: d.disponibilitat });
  if (cobrat) pagamentRegistra_(codi, d.nom, 'Inscripció', d.tarifa, '', 'Cobrament', '');
  neteja_();
  if (d.talla) adminTallaGuardar_({ codi: codi, talla: d.talla, estat: ESTATS_TALLA_[0] });
  neteja_();
  return { ok: true, creats: [{ codi: codi, nom: d.nom, cat: d.cat }] };
}

function adminMarcar_(r) {
  const codi = String(r.codi).trim().toUpperCase();
  const via = Number(r.via);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  if (!participants_().some(function (p) { return p.codi === codi; }))
    return { ok: false, error: 'Codi no vàlid' };
  const s = sheet_('Registres');
  if (r.valor) {
    if (fetes_(codi).indexOf(via) < 0) {
      s.appendRow([new Date().toISOString(), codi, via, false]);
      neteja_();
    }
  } else {
    const v = s.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][1]) === codi && Number(v[i][2]) === via) {
        s.getRange(i + 1, 4).setValue(true);
      }
    }
    neteja_();
  }
  return { ok: true, fetes: fetes_(codi) };
}

function adminTokens_() {
  const t = {};
  for (let v = 1; v <= NUM_VIES; v++) t[v] = token_(v);
  return { ok: true, tokens: t };
}

/* ---------- informació de les vies (nom, text, foto) ---------- */

function viesSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Vies');
  if (!s) {
    s = ss.insertSheet('Vies');
    s.appendRow(['Via', 'Nom', 'Text', 'Foto', 'Equipada']);
  } else if (!s.getRange(1, 5).getValue()) {
    s.getRange(1, 5).setValue('Equipada');   // fulls antics: s'afegeix la columna
  }
  return s;
}

function vies_() {
  const out = memoitza_('vies', function () {
    const o = {};
    viesSheet_().getDataRange().getValues().slice(1).forEach(function (f) {
      const n = Number(f[0]);
      if (n >= 1 && n <= NUM_VIES) {
        // estricte: només «Equipada» = TRUE compta; buit, FALSE o absent = no equipada
        o[n] = { nom: String(f[1] || ''), text: String(f[2] || ''), foto: String(f[3] || ''), eq: viaEquipadaCel_(f[4]) };
      }
    });
    // estricte: una via sense fila al full no està equipada
    for (let n = 1; n <= NUM_VIES; n++) if (!o[n]) o[n] = { nom: '', text: '', foto: '', eq: false };
    return o;
  });
  return { ok: true, vies: out };
}

function adminViesGuardar_(r) {
  const via = Number(r.via);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  const nom = String(r.nom || '').slice(0, 80);
  const text = String(r.text || '').slice(0, 1500);
  const foto = String(r.foto || '').trim().slice(0, 500);
  if (foto && !/^(https:\/\/|fotos\/)/.test(foto))
    return { ok: false, error: "L'enllaç de la foto ha de començar per https:// o fotos/" };
  const s = viesSheet_();
  const v = s.getDataRange().getValues();
  let fila = -1, abansEq = true;
  for (let i = 1; i < v.length; i++) {
    if (Number(v[i][0]) === via) { fila = i; abansEq = viaEquipadaCel_(v[i][4]); break; }
  }
  // si no s'envia «equipada», es manté l'estat que ja tenia
  const eq = (r.equipada === undefined || r.equipada === null) ? abansEq : !!r.equipada;
  if (fila >= 0) {
    s.getRange(fila + 1, 2, 1, 3).setValues([[nom, text, foto]]);
    s.getRange(fila + 1, 5).setValue(eq);
  } else {
    s.appendRow([via, nom, text, foto, eq]);
  }
  neteja_();
  // avís automàtic a tots els participants: «La via N ja està equipada»
  let avis = false;
  // l'avís surt sol cada vegada que una via passa de «sense equipar» a «equipada»
  if (eq && !abansEq) {
    adminAvisGuardar_({ titol: ('Via ' + via + ' equipada').slice(0, 80), text: 'La via ' + via + (nom ? ' (' + nom + ')' : '') + ' ja està equipada. Ja la pots escalar i apuntar!', fixat: false });
    avis = true;
  }
  return { ok: true, eq: eq, avis: avis };
}

// marca o desmarca totes les vies com a equipades d'un sol cop (sense avisos individuals als participants)
function adminViesEquipaTot_(r) {
  const eq = !!r.equipada;
  const s = viesSheet_();
  const v = s.getDataRange().getValues();
  const fila = {};
  for (let i = 1; i < v.length; i++) { const n = Number(v[i][0]); if (n >= 1 && n <= NUM_VIES) fila[n] = i + 1; }
  for (let n = 1; n <= NUM_VIES; n++) {
    if (fila[n]) s.getRange(fila[n], 5).setValue(eq);
    else s.appendRow([n, '', '', '', eq]);
  }
  neteja_();
  return { ok: true, eq: eq };
}

/* ---------- perfil, publicacions i reaccions ---------- */

const EMOJIS = ['🔥', '💪', '👏', '😮'];
const MAX_PUBS_VIA = 3;     // per participant i via
const MAX_PUBS_DIA = 15;    // per participant i dia

function fulla2_(nom, caps, textCols) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(nom);
  if (!s) {
    s = ss.insertSheet(nom);
    s.appendRow(caps);
    (textCols || []).forEach(function (c) { s.getRange(1, c, s.getMaxRows(), 1).setNumberFormat('@'); });
  }
  return s;
}
const fPerfils_ = function () {
  const s = fulla2_('Perfils', ['Codi', 'Nom', 'Foto', 'Instagram'], [1, 2, 3, 4]);
  if (!s.getRange(1, 4).getValue()) { s.getRange(1, 4).setValue('Instagram'); s.getRange(1, 4, s.getMaxRows(), 1).setNumberFormat('@'); }   // fulls antics
  return s;
};
const fPubs_ = function () { return fulla2_('Publicacions', ['Id', 'Via', 'Codi', 'Data', 'Tipus', 'Url', 'Text', 'Esborrat'], [1, 3, 4, 5, 6, 7]); };
const fReac_ = function () { return fulla2_('Reaccions', ['Pub', 'Codi', 'Emoji'], [1, 2, 3]); };

function netejaText_(s, max) {
  s = String(s === undefined || s === null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function urlCloud_(u, tipus) {
  u = String(u || '').trim();
  const re = tipus === 'video'
    ? /^https:\/\/res\.cloudinary\.com\/[A-Za-z0-9_-]+\/video\/upload\/[A-Za-z0-9_\-\/.,]+$/
    : /^https:\/\/res\.cloudinary\.com\/[A-Za-z0-9_-]+\/image\/upload\/[A-Za-z0-9_\-\/.,]+$/;
  return re.test(u) && u.length <= 400 ? u : '';
}
function codiValid_(codi) {
  codi = String(codi || '').trim().toUpperCase();
  return participants_().filter(function (p) { return p.codi === codi && p.pagat; })[0] || null;
}

function perfils_() {
  const o = {};
  fPerfils_().getDataRange().getValues().slice(1).forEach(function (f) {
    if (f[0]) o[String(f[0])] = { nom: String(f[1] || ''), foto: String(f[2] || ''), ig: String(f[3] || '') };
  });
  return o;
}

function perfilGuardar_(r) {
  const p = codiValid_(r.codi);
  if (!p) return { ok: false, error: 'Codi no vàlid' };
  const nom = netejaText_(r.nom, 60);
  if (nom.length < 2) return { ok: false, error: 'Escriu el teu nom i cognoms' };
  const foto = r.foto ? urlCloud_(r.foto, 'image') : '';
  if (r.foto && !foto) return { ok: false, error: 'Foto no vàlida' };
  // Instagram (opcional): s'accepta «@usuari» o l'enllaç del perfil
  let ig = String(r.instagram === undefined || r.instagram === null ? '' : r.instagram).trim();
  ig = ig.replace(/^https?:\/\/(www\.)?instagram\.com\//i, '').replace(/[\/?#].*$/, '').replace(/^@+/, '');
  if (ig && !/^[A-Za-z0-9._]{1,30}$/.test(ig)) return { ok: false, error: "L'usuari d'Instagram no és vàlid" };
  const s = fPerfils_(), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === p.codi) {
      // si no s'envia l'Instagram, es conserva el que ja hi havia
      if (r.instagram === undefined) ig = String(v[i][3] || '');
      s.getRange(i + 1, 2, 1, 3).setValues([[nom, foto, ig]]); neteja_(); return { ok: true, nom: nom, foto: foto, ig: ig };
    }
  }
  s.appendRow([p.codi, nom, foto, ig]);
  neteja_();
  return { ok: true, nom: nom, foto: foto, ig: ig };
}

function llegeixPubs_() {
  return fPubs_().getDataRange().getValues().slice(1).filter(function (f) { return f[0] && f[7] !== true && f[7] !== 'TRUE'; })
    .map(function (f) { return { id: String(f[0]), via: Number(f[1]), codi: String(f[2]), t: String(f[3]), tipus: String(f[4]), url: String(f[5]), text: String(f[6] || '') }; });
}

function formatPubs_(pubs, codiJo) {
  const perfils = {}, nomsBase = {};
  participants_().forEach(function (p) { perfils[p.codi] = p; });
  const ids = {}; pubs.forEach(function (p) { ids[p.id] = { n: {}, jo: [] }; });
  fReac_().getDataRange().getValues().slice(1).forEach(function (f) {
    const x = ids[String(f[0])]; if (!x) return;
    const e = String(f[2]);
    x.n[e] = (x.n[e] || 0) + 1;
    if (String(f[1]) === codiJo) x.jo.push(e);
  });
  return pubs.map(function (p) {
    const a = perfils[p.codi] || { nom: '?', foto: '' };
    return { id: p.id, via: p.via, nom: a.nom, foto: a.foto, tipus: p.tipus, url: p.url, text: p.text, t: p.t,
             meu: p.codi === codiJo, reac: ids[p.id].n, jo: ids[p.id].jo };
  });
}

function publicacions_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  if (!codiValid_(codi)) return { ok: false, error: 'Codi no vàlid' };
  const via = Number(r.via);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  const l = llegeixPubs_().filter(function (p) { return p.via === via; })
    .sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 60);
  return { ok: true, pubs: formatPubs_(l, codi) };
}

function publicar_(r) {
  const p = codiValid_(r.codi);
  if (!p) return { ok: false, error: 'Codi no vàlid' };
  const via = Number(r.via);
  if (!(via >= 1 && via <= NUM_VIES)) return { ok: false, error: 'Via inexistent' };
  const tipus = r.tipus === 'video' ? 'video' : 'foto';
  const url = urlCloud_(r.url, tipus === 'video' ? 'video' : 'image');
  if (!url) return { ok: false, error: 'Fitxer no vàlid' };
  const avui = new Date().toISOString().slice(0, 10);
  const meves = llegeixPubs_().filter(function (x) { return x.codi === p.codi; });
  if (meves.filter(function (x) { return x.via === via; }).length >= MAX_PUBS_VIA)
    return { ok: false, error: 'Ja has penjat ' + MAX_PUBS_VIA + ' publicacions en aquesta via. Esborra\'n alguna per penjar-ne més.' };
  if (meves.filter(function (x) { return x.t.slice(0, 10) === avui; }).length >= MAX_PUBS_DIA)
    return { ok: false, error: 'Has arribat al límit de publicacions d\'avui' };
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  fPubs_().appendRow([id, via, p.codi, new Date().toISOString(), tipus, url, netejaText_(r.text, 200), false]);
  return { ok: true, id: id };
}

function trobaPub_(id) {
  const s = fPubs_(), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(id) && v[i][7] !== true && v[i][7] !== 'TRUE') return { s: s, fila: i + 1, codi: String(v[i][2]) };
  }
  return null;
}

function pubEsborrar_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  if (!codiValid_(codi)) return { ok: false, error: 'Codi no vàlid' };
  const x = trobaPub_(r.id);
  if (!x) return { ok: false, error: 'No existeix' };
  if (x.codi !== codi) return { ok: false, error: 'Només pots esborrar les teves publicacions' };
  x.s.getRange(x.fila, 8).setValue(true);
  return { ok: true };
}

function reaccionar_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  if (!codiValid_(codi)) return { ok: false, error: 'Codi no vàlid' };
  const emoji = String(r.emoji || '');
  if (EMOJIS.indexOf(emoji) < 0) return { ok: false, error: 'Reacció no vàlida' };
  if (!trobaPub_(r.id)) return { ok: false, error: 'No existeix' };
  const s = fReac_(), v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][0]) === String(r.id) && String(v[i][1]) === codi && String(v[i][2]) === emoji) {
      s.deleteRow(i + 1);
      return { ok: true, actiu: false };
    }
  }
  s.appendRow([String(r.id), codi, emoji]);
  return { ok: true, actiu: true };
}

function adminPublicacions_() {
  const l = llegeixPubs_().sort(function (a, b) { return a.t < b.t ? 1 : -1; }).slice(0, 80);
  const f = formatPubs_(l, '');
  return { ok: true, pubs: f };
}
function adminPubEsborrar_(r) {
  const x = trobaPub_(r.id);
  if (!x) return { ok: false, error: 'No existeix' };
  x.s.getRange(x.fila, 8).setValue(true);
  return { ok: true };
}

/* ---------- edició de participants (pagament i codi) ---------- */

function canviaCodiAFulla_(nomFulla, col, vell, nou) {
  const s = SpreadsheetApp.getActive().getSheetByName(nomFulla);
  if (!s) return;
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][col - 1]).toUpperCase() === vell) s.getRange(i + 1, col).setValue(nou);
  }
  neteja_();
}

function adminParticipantEditar_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  const s = sheet_('Participants'), v = s.getDataRange().getValues();
  let fila = -1;
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).toUpperCase() === codi) { fila = i + 1; break; }
  if (fila < 0) return { ok: false, error: 'Participant inexistent' };
  // el pagament no es canvia directament: cal un cobrament o una rectificació (queden registrats)
  const pagatAra = !(v[fila - 1][4] === false || String(v[fila - 1][4]).toUpperCase() === 'FALSE');
  if (r.pagat !== undefined && r.pagat !== null && !!r.pagat !== pagatAra)
    return { ok: false, error: 'El pagament es canvia amb un cobrament o una rectificació, així queda registrat' };
  if (s.getRange(1, 5).getValue() !== 'Pagat') s.getRange(1, 5).setValue('Pagat');
  let nouCodi = codi;
  if (r.nouCodi !== undefined && r.nouCodi !== null && String(r.nouCodi).trim() !== '') {
    nouCodi = String(r.nouCodi).trim().toUpperCase();
    if (!/^[A-Z0-9]{3,8}$/.test(nouCodi)) return { ok: false, error: 'El codi ha de tenir entre 3 i 8 lletres o xifres (sense espais ni accents)' };
    if (nouCodi !== codi && participants_().some(function (p) { return p.codi === nouCodi; }))
      return { ok: false, error: 'Aquest codi ja el té un altre participant' };
  }
  if (nouCodi !== codi) {
    s.getRange(fila, 1).setValue(nouCodi);
    // les vies, publicacions, reaccions i el perfil segueixen el codi nou
    canviaCodiAFulla_('Registres', 2, codi, nouCodi);
    canviaCodiAFulla_('Publicacions', 3, codi, nouCodi);
    canviaCodiAFulla_('Reaccions', 2, codi, nouCodi);
    canviaCodiAFulla_('Perfils', 1, codi, nouCodi);
    canviaCodiAFulla_('Ocults', 1, codi, nouCodi);
    canviaCodiAFulla_('Alertes', 2, codi, nouCodi);
    canviaCodiAFulla_('Samarretes', 1, codi, nouCodi);
    canviaCodiAFulla_('Alertes', 4, codi, nouCodi);
  }
  if (r.pagat !== undefined && r.pagat !== null) s.getRange(fila, 5).setValue(!!r.pagat);
  neteja_();
  return { ok: true, codi: nouCodi };
}


// esborra un participant i tot el que li pertany (no es pot desfer)
function esborraFiles_(nomFulla, col, codi) {
  const s = SpreadsheetApp.getActive().getSheetByName(nomFulla);
  if (!s) return;
  const v = s.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][col - 1]).toUpperCase() === codi) s.deleteRow(i + 1);
  }
  neteja_();
}

function adminParticipantEsborrar_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  if (!participants_().some(function (p) { return p.codi === codi; }))
    return { ok: false, error: 'Participant inexistent' };
  esborraFiles_('Registres', 2, codi);
  esborraFiles_('Publicacions', 3, codi);
  esborraFiles_('Reaccions', 2, codi);
  esborraFiles_('Perfils', 1, codi);
  esborraFiles_('Ocults', 1, codi);
  esborraFiles_('Alertes', 2, codi);
  esborraFiles_('Alertes', 4, codi);
  esborraFiles_('Final', 1, codi);
  esborraFiles_('Participants', 1, codi);
  return { ok: true };
}

/* ---------- la final ---------- */
// 4 vies de final; cada finalista n'escala 2 a escollir. Cada via té punts per Top i per Zona.
// Punts per defecte: creixen amb la dificultat i la zona val el 40 % del top.
const FINAL_VIES = 4;
const FINAL_PUNTS_DEF = [[100, 40], [150, 60], [200, 80], [250, 100]];
const FINAL_MAX_VIES = 2;
const fFinal_ = function () { return fulla2_('Final', ['Codi', 'Via', 'Resultat', 'Hora', 'Intent', 'Lot'], [1, 3, 4, 5, 6]); };
// lot de la final en curs: cada final nova té el seu, i els resultats de les anteriors no es toquen
function finalLot_() { return String(cfg_().final_lot || ''); }
function finalAcabada_() { return cfg_().final_acabada === 'si'; }

function finalPunts_() {
  const c = cfg_(), o = [];
  for (let i = 1; i <= FINAL_VIES; i++) {
    const t = Number(c['final_v' + i + '_top']), z = Number(c['final_v' + i + '_zona']);
    o.push({
      top: t >= 0 && c['final_v' + i + '_top'] !== '' && c['final_v' + i + '_top'] !== undefined ? t : FINAL_PUNTS_DEF[i - 1][0],
      zona: z >= 0 && c['final_v' + i + '_zona'] !== '' && c['final_v' + i + '_zona'] !== undefined ? z : FINAL_PUNTS_DEF[i - 1][1]
    });
  }
  return o;
}

function setCfg_(clau, valor) {
  const s = sheet_('Config'), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === clau) { s.getRange(i + 1, 2).setValue(valor); neteja_(); return; }
  }
  s.appendRow([clau, valor]);
  neteja_();
}

function adminFinalPunts_(r) {
  const p = r.punts || [];
  if (p.length !== FINAL_VIES) return { ok: false, error: 'Punts no vàlids' };
  for (let i = 0; i < FINAL_VIES; i++) {
    const t = Number(p[i].top), z = Number(p[i].zona);
    if (!(t >= 0 && t <= 10000 && z >= 0 && z <= t)) return { ok: false, error: 'Via ' + (i + 1) + ': la zona no pot valer més que el top' };
  }
  for (let i = 0; i < FINAL_VIES; i++) {
    setCfg_('final_v' + (i + 1) + '_top', Math.round(Number(p[i].top)));
    setCfg_('final_v' + (i + 1) + '_zona', Math.round(Number(p[i].zona)));
  }
  return finalRanking_();
}

// resultats guardats: { codi: { via: 'T'|'Z'|'0' } }
// de dos resultats d'una mateixa via es queda el millor: top > zona > 0 (el top substitueix la zona)
function millorRes_(a, b) {
  if (!a) return b;
  return ORDRE_RES_[b] > ORDRE_RES_[a] ? b : a;
}
function finalResultats_() {
  const o = {};
  const lot = finalLot_();
  valors_('fin', 'Final').slice(1).forEach(function (f) {
    if (!f[0] || !f[2] || String(f[5] || '') !== lot) return;
    const c = String(f[0]), v = Number(f[1]);
    o[c] = o[c] || {};
    o[c][v] = millorRes_(o[c][v], String(f[2]));
  });
  return o;
}

// es calcula una sola vegada per petició (les escriptures criden neteja_ i la tornen a calcular)
function finalRanking_() {
  if (!frMemo_) frMemo_ = finalRankingCalc_();
  return frMemo_;
}
function finalRankingCalc_() {
  const punts = finalPunts_(), res = finalResultats_();
  const q = classificacio_('', true);
  const conf = finalConfirmada_();
  // candidats: tota la classificatòria de cada categoria, per a la confirmació de Recepció
  const candidats = {};
  Object.keys(CATS).forEach(function (k) {
    // prov = proposta inicial (6 primers, o empats al darrer lloc); Recepció la pot canviar
    candidats[k] = (q.cats[k] || []).map(function (x) { return { codi: x.codi, nom: x.nom, pos: x.pos, prov: x.pos <= FINALISTES }; });
  });
  // finalistes = els FINALISTES primers de cada categoria; el dorsal l'assigna l'organització
  const cats = {};
  let hiHa = false;
  Object.keys(CATS).forEach(function (k) {
    // passen els FINALISTES primers llocs; si hi ha empat al darrer lloc, entren tots els empatats
    // només són finalistes els confirmats per Recepció; abans, el llistat és provisional
    const seleccio = conf && conf.cats && conf.cats[k];
    const esFinalista = function (x) { return !!seleccio && seleccio.indexOf(x.codi) >= 0; };
    const llista = (q.cats[k] || []).filter(esFinalista).map(function (x) {
      const codi = x.codi;
      const rv = res[codi] || {};
      let total = 0, tops = 0, zones = 0, fetes = 0;
      for (let i = 1; i <= FINAL_VIES; i++) {
        if (!rv[i]) continue;
        fetes++;
        if (rv[i] === 'T') { total += punts[i - 1].top; tops++; }
        else if (rv[i] === 'Z') { total += punts[i - 1].zona; zones++; }
      }
      if (fetes) hiHa = true;
      return { codi: codi, dorsal: dorsalDe_(codi), nom: x.nom, posQ: x.pos, res: rv, total: total, tops: tops, zones: zones, fetes: fetes };
    });
    // ordre: més punts, més tops, més zones i, per últim, millor posició a la classificatòria
    const ord = llista.slice().sort(function (a, b) {
      return b.total - a.total || b.tops - a.tops || b.zones - a.zones || a.posQ - b.posQ;
    });
    // empat = mateixos punts, tops i zones; comparteixen posició (1,1,3...)
    const igual = function (a, b) { return a.fetes > 0 && b.fetes > 0 && a.total === b.total && a.tops === b.tops && a.zones === b.zones; };
    ord.forEach(function (x, i) {
      x.pos = i > 0 && igual(ord[i - 1], x) ? ord[i - 1].pos : i + 1;
      x.empat = ord.some(function (y) { return y !== x && igual(x, y); });
    });
    cats[k] = { ordre: ord, llista: llista };
  });
  const cf = cfg_();
  const confirmada = {
    confirmada: !!conf, t: conf ? conf.t : '', tancada: tancat_(), tancament: tancamentDate_() ? Utilities.formatDate(tancamentDate_(), 'Europe/Madrid', 'dd/MM/yyyy HH:mm') : ''
  };
  return { ok: true, punts: punts, maxVies: FINAL_MAX_VIES, hiHa: hiHa, cats: cats, candidats: candidats, confirmada: confirmada, acabada: cf.final_acabada === 'si', acabadaT: String(cf.final_acabada_t || '') };
}
// confirmació manual dels finalistes (Config «final_confirmada», JSON {cats:{cat:[codis]}, t})
function finalConfirmada_() {
  try { const v = cfg_().final_confirmada; if (!v) return null; const o = JSON.parse(String(v)); return o && o.cats ? o : null; } catch (e) { return null; }
}
// Recepció confirma o reconfirma els finalistes de cada categoria (es pot repetir fins a la final)
function adminFinalConfirma_(r) {
  if (finalAcabada_()) return { ok: false, error: 'La final ja està finalitzada' };
  const entrada = r.cats || {}, valid = {};
  const clas = classificacio_('', true);
  Object.keys(CATS).forEach(function (k) {
    const permesos = (clas.cats[k] || []).map(function (x) { return x.codi; });
    valid[k] = (Array.isArray(entrada[k]) ? entrada[k] : []).map(function (c) { return String(c).trim().toUpperCase(); })
      .filter(function (c, i, a) { return permesos.indexOf(c) >= 0 && a.indexOf(c) === i; });
  });
  // avís només als que són nous a la final (no es repeteix si Recepció reconfirma)
  const abans = finalConfirmada_(), jaHi = {};
  if (abans) Object.keys(abans.cats).forEach(function (k) { (abans.cats[k] || []).forEach(function (c) { jaHi[c] = true; }); });
  setCfg_('final_confirmada', JSON.stringify({ cats: valid, t: Utilities.formatDate(new Date(), 'Europe/Madrid', 'dd/MM/yyyy HH:mm') }));
  const nous = [];
  Object.keys(valid).forEach(function (k) { valid[k].forEach(function (c) { if (!jaHi[c]) nous.push({ codi: c, cat: k }); }); });
  const nomDe = {};
  participants_().forEach(function (p) { nomDe[p.codi] = p.nom; });
  nous.forEach(function (x) {
    avisaFinal_(x.codi, 'Ets a la final!', 'Enhorabona, ' + String(nomDe[x.codi] || '').split(' ')[0] + ': has passat a la final de ' + CATS[x.cat] + '. Consulta la pantalla de la final.');
  });
  return finalRanking_();
}
// avís personal (Alertes): apareix a la pestanya d'avisos del participant
function avisaFinal_(codi, titol, text) {
  const s = fAlertes_();
  s.appendRow([Utilities.getUuid().slice(0, 8), codi, new Date().toISOString(), 'Recepció', titol, text]);
  neteja_(['ale']);
}

// versió pública: sense codis (el codi és la clau d'accés)
// dorsal assignat per l'organització (Config: dorsal_CODI); '—' si encara no n'hi ha
function dorsalDe_(codi) {
  const v = cfg_()['dorsal_' + codi];
  return v === undefined || v === null || String(v).trim() === '' ? '—' : String(v);
}
// l'organització assigna el dorsal a un finalista (buit = l'esborra); no es poden repetir
function adminDorsal_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  if (!participants_().some(function (p) { return p.codi === codi; })) return { ok: false, error: 'Codi no vàlid' };
  const dors = String(r.dorsal || '').trim().toUpperCase().slice(0, 6);
  const c = cfg_();
  if (dors) {
    const repetit = Object.keys(c).some(function (k) { return k.indexOf('dorsal_') === 0 && k !== 'dorsal_' + codi && String(c[k]).trim().toUpperCase() === dors; });
    if (repetit) return { ok: false, error: 'Aquest dorsal ja està assignat' };
  }
  setCfg_('dorsal_' + codi, dors);
  return finalRanking_();
}
/* ---------- intents de la final: 2 per finalista (via + resultat) ----------
   Full 'Final': Codi, Via, Resultat, Hora, Intent (1 o 2).
   Regles: una via només pot tenir un top; no es poden sumar dues zones a la mateixa via;
   si hi ha top, la zona no puntua. Un intent és d'una sola via (només el jutge d'aquella via el toca). */
const ORDRE_RES_ = { '0': 0, Z: 1, T: 2 };
function intentsMapa_() {
  const m = {}, lot = finalLot_();
  const v = fFinal_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    const codi = String(v[i][0]).toUpperCase(), it = Number(v[i][4]);
    if (!codi || (it !== 1 && it !== 2) || String(v[i][5] || '') !== lot) continue;
    (m[codi] = m[codi] || [{ intent: 1, via: 0, res: '', fila: 0 }, { intent: 2, via: 0, res: '', fila: 0 }])[it - 1] =
      { intent: it, via: Number(v[i][1]), res: String(v[i][2] || ''), fila: i + 1 };
  }
  return m;
}
function intentsDe_(codi, mapa) {
  return (mapa && mapa[codi]) || [{ intent: 1, via: 0, res: '', fila: 0 }, { intent: 2, via: 0, res: '', fila: 0 }];
}
// marca (o esborra si res és '') l'intent d'un finalista a una via; retorna un error o null
function marcaIntent_(codi, via, intent, res) {
  if (finalAcabada_()) return "Aquesta final ja està finalitzada: obre'n una de nova per puntuar";
  const its = intentsDe_(codi, intentsMapa_());
  const ac = its[intent - 1], altre = its[2 - intent];
  if (ac.res && ac.via !== via) return "Aquest intent ja està puntuat en una altra via";
  if (!res) {
    if (ac.fila) fFinal_().getRange(ac.fila, 3).setValue('');
    neteja_(['fin']);
    return null;
  }
  if (altre.res && altre.via === via) {
    if (altre.res === 'T') return "Ja s'ha puntuat el top en aquesta via: no es pot repetir";
    if (altre.res === 'Z' && res === 'Z') return 'No es poden puntuar dues zones a la mateixa via';
  }
  const s = fFinal_(), ara = new Date().toISOString();
  if (ac.fila) { s.getRange(ac.fila, 2).setValue(via); s.getRange(ac.fila, 3).setValue(res); s.getRange(ac.fila, 4).setValue(ara); }
  else s.appendRow([codi, via, res, ara, intent, finalLot_()]);
  neteja_(['fin']);
  return null;
}
// l'admin marca una via: ocupa l'intent d'aquella via o el primer intent lliure
function marcaFinalAdmin_(codi, via, val) {
  const its = intentsDe_(codi, intentsMapa_());
  if (!val) {
    const x = its.find(function (i) { return i.res && i.via === via; });
    return x ? marcaIntent_(codi, via, x.intent, '') : null;
  }
  const slot = its.find(function (i) { return i.res && i.via === via; }) || its.find(function (i) { return !i.res; });
  if (!slot) return 'Aquest finalista ja té els 2 intents puntuats';
  return marcaIntent_(codi, via, slot.intent, val);
}

/* ---------- personal: recepció i jutges entren amb usuari i codi (com els participants) ----------
   Recepció: usuari «Recepció», codi = Config «pin_admin» (gestió completa).
   Jutges: «Jutge.F» (vies 1 i 2) i «Jutge.M» (vies 3 i 4), codi a Config «jutge_F_codi» / «jutge_M_codi». */
const JUTGES_ = {
  'jutge.f': { nom: 'Jutge.F', codi: 'jutge_F_codi', vies: [1, 2] },
  'jutge.m': { nom: 'Jutge.M', codi: 'jutge_M_codi', vies: [3, 4] }
};
// null = no és personal (cal provar com a participant); {error} = codi incorrecte; {ok:true,...} = dins
function staffLogin_(usuari, codi) {
  const n = normNom_(usuari).replace(/\s+/g, '');
  const esRec = n === 'recepcio', j = JUTGES_[n];
  if (!esRec && !j) return null;
  const cache = CacheService.getScriptCache(), clau = 'staff_' + n;
  const fallades = Number(cache.get(clau) || 0);
  if (fallades >= 8) return { error: 'Massa intents. Espera uns 15 minuts i torna-ho a provar.' };
  codi = String(codi || '').trim().toUpperCase();
  let ok = null;
  if (esRec && codi && codi === String(cfg_().pin_admin).trim().toUpperCase()) ok = { ok: true, rol: 'recepcio', nom: 'Recepció' };
  if (j && codi && codi === String(cfg_()[j.codi] || '').trim().toUpperCase()) ok = { ok: true, rol: 'jutge', nom: j.nom, vies: j.vies };
  if (!ok) { cache.put(clau, String(fallades + 1), 900); return { error: 'Usuari o codi incorrectes' }; }
  cache.remove(clau);
  return ok;
}
// dades que veu el jutge: tots els finalistes amb els seus intents (sense codis d'accés)
function jutgeDades_(vies, nom) {
  const fr = finalRanking_(), mapa = intentsMapa_(), llista = [];
  Object.keys(fr.cats).forEach(function (k) {
    fr.cats[k].llista.forEach(function (x) {
      llista.push({
        dorsal: x.dorsal, nom: x.nom, cat: k,
        intents: intentsDe_(x.codi, mapa).map(function (i) { return { intent: i.intent, via: i.via, res: i.res }; })
      });
    });
  });
  return { ok: true, nom: nom, vies: vies, finalistes: llista };
}
function jutgeSessio_(r) {
  const st = staffLogin_(r.usuari, r.codi);
  if (!st) return { ok: false, error: 'Usuari o codi incorrectes' };
  if (st.error) return { ok: false, error: st.error };
  if (st.rol !== 'jutge') return { ok: false, error: 'Aquest usuari no és de jutge' };
  return st;
}
function jutgeLogin_(r) {
  const st = jutgeSessio_(r);
  return st.ok ? jutgeDades_(st.vies, st.nom) : st;
}
function jutgeMarca_(r) {
  const st = jutgeSessio_(r);
  if (!st.ok) return st;
  const v = Number(r.via);
  if (st.vies.indexOf(v) < 0) return { ok: false, error: 'Aquesta via no és de la teva assignació' };
  const dors = String(r.dorsal || '').trim().toUpperCase();
  if (!dors) return { ok: false, error: 'Tria un participant' };
  const fr = finalRanking_();
  let f = null;
  Object.keys(fr.cats).forEach(function (k) {
    fr.cats[k].llista.forEach(function (x) { if (!f && String(x.dorsal).toUpperCase() === dors) f = x; });
  });
  if (!f) return { ok: false, error: 'Dorsal no trobat entre els finalistes' };
  const intent = Number(r.intent), res = String(r.res || '');
  if (intent !== 1 && intent !== 2) return { ok: false, error: 'Intent no vàlid' };
  if (['T', 'Z', '0', ''].indexOf(res) < 0) return { ok: false, error: 'Resultat no vàlid' };
  const err = marcaIntent_(f.codi, v, intent, res);
  if (err) return { ok: false, error: err };
  return jutgeDades_(st.vies, st.nom);
}
function adminJutges_() {
  const c = cfg_(), o = [];
  for (let v = 1; v <= FINAL_VIES; v++) o.push({ via: v, nom: String(c['jutge_' + v + '_nom'] || ''), pin: String(c['jutge_' + v + '_pin'] || '') });
  return { ok: true, jutges: o };
}
function adminJutgesGuardar_(r) {
  (r.jutges || []).forEach(function (j) {
    const v = Number(j.via);
    if (!(v >= 1 && v <= FINAL_VIES)) return;
    setCfg_('jutge_' + v + '_nom', netejaText_(String(j.nom || ''), 40));
    setCfg_('jutge_' + v + '_pin', String(j.pin || '').trim().slice(0, 12));
  });
  return adminJutges_();
}

/* ---------- sessions per dispositiu (token, no es guarda el codi al mòbil) ----------
   Pestanya «Sessions»: Hash (SHA-256 del token), Usuari, Codi (només participants), Rol, Creada, Caduca */
const DIES_SESSIO_ = 30;
function hashToken_(t) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t)); }
function sessioCrea_(r, res) {
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const s = fullaOCrea_('Sessions', ['Hash', 'Usuari', 'Codi', 'Rol', 'Creada', 'Caduca']);
  const ara = new Date();
  const rol = res.rol || 'participant';
  s.appendRow([hashToken_(token), String(r.usuari || ''), rol === 'participant' ? String(r.codi || '') : '', rol, ara, new Date(ara.getTime() + DIES_SESSIO_ * 86400000)]);
  return token;
}
// retorna {usuari, codi, rol} si el token és vàlid i no ha caducat; si no, null
function sessioBusca_(token) {
  if (!token) return null;
  const h = hashToken_(String(token)), ara = new Date();
  const s = fullaOCrea_('Sessions', ['Hash', 'Usuari', 'Codi', 'Rol', 'Creada', 'Caduca']);
  const files = s.getDataRange().getValues();
  for (let i = 1; i < files.length; i++) {
    if (String(files[i][0]) === h && new Date(files[i][5]) > ara) {
      return { usuari: String(files[i][1]), codi: String(files[i][2]), rol: String(files[i][3]) };
    }
  }
  return null;
}
function sessioTanca_(token) {
  if (!token) return { ok: true };
  const h = hashToken_(String(token));
  const s = fullaOCrea_('Sessions', ['Hash', 'Usuari', 'Codi', 'Rol', 'Creada', 'Caduca']);
  const files = s.getDataRange().getValues();
  for (let i = 1; i < files.length; i++) {
    if (String(files[i][0]) === h) s.getRange(i + 1, 6).setValue(new Date(0));
  }
  return { ok: true };
}
// omple usuari i codi (o pin de recepció) a partir del token; el client mai els veu
function resoldreToken_(r) {
  const s = sessioBusca_(r.token);
  if (!s) return { ok: false, error: 'La sessió ha caducat. Torna a entrar.', caducada: true };
  if (s.rol === 'participant') { r.usuari = s.usuari; r.codi = s.codi; return null; }
  // recepció: NO es toca r.codi (és el codi del participant que gestiona l'acció)
  if (s.rol === 'recepcio') { r.usuari = 'Recepció'; r.pin = String(cfg_().pin_admin); return null; }
  const j = JUTGES_[normNom_(s.usuari).replace(/\s+/g, '')];
  if (!j) return { ok: false, error: 'La sessió ha caducat. Torna a entrar.', caducada: true };
  r.usuari = j.nom; r.codi = String(cfg_()[j.codi] || '');
  return null;
}
// restaura la sessió: el mateix que inici, però sense demanar el codi
function sessioRestaura_(r) {
  const res = inici_(r);
  if (!res || !res.ok) return res;
  res.usuari = r.usuari;
  if (!res.rol) res.codi = r.codi;   // participants: el codi el torna a posar el token; mai es guarda al dispositiu
  return res;
}

/* ---------- samarretes i pagaments (recepció) ----------
   Samarretes: Codi, Nom, Talla, Quantitat, Preu unitari, Estat pagament, Estat comanda, Observacions
   Pagaments:  Data, Codi, Nom, Concepte, Import, Mètode, Observacions */
function fullaOCrea_(nom, caps) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(nom);
  if (!s) { s = ss.insertSheet(nom); s.appendRow(caps); }
  return s;
}
function adminSamarretesLlista_() {
  const s = fullaOCrea_('Samarretes', ['Codi', 'Nom', 'Talla', 'Quantitat', 'Preu unitari', 'Estat pagament', 'Estat comanda', 'Observacions']);
  const llista = s.getDataRange().getValues().slice(1).filter(function (f) { return f[0] && Number(f[3]) > 0; }).map(function (f) {
    return { codi: String(f[0]), nom: String(f[1]), talla: String(f[2] || ''), quantitat: Number(f[3]) || 0,
      preu: f[4] === '' ? '' : Number(f[4]), estatPagament: String(f[5] || ''), estatComanda: String(f[6] || ''), obs: String(f[7] || '') };
  });
  return { ok: true, llista: llista };
}
function adminSamarretaGuardar_(r) {
  const codi = String(r.codi || '').trim();
  const part = participants_().filter(function (p) { return p.codi === codi; })[0];
  if (!part) return { ok: false, error: 'Participant no trobat' };
  const quant = Math.max(0, Math.min(20, Number(r.quantitat) || 0));
  const s = fullaOCrea_('Samarretes', ['Codi', 'Nom', 'Talla', 'Quantitat', 'Preu unitari', 'Estat pagament', 'Estat comanda', 'Observacions']);
  const files = s.getDataRange().getValues();
  let fila = 0;
  for (let i = 1; i < files.length; i++) if (String(files[i][0]) === codi) { fila = i + 1; break; }
  const dades = [codi, part.nom, netejaText_(String(r.talla || ''), 10), quant,
    (r.preu === '' || r.preu === null || r.preu === undefined) ? '' : Number(r.preu) || 0,
    netejaText_(String(r.estatPagament || ''), 20), netejaText_(String(r.estatComanda || ''), 20), netejaText_(String(r.obs || ''), 120)];
  if (fila) s.getRange(fila, 1, 1, 8).setValues([dades]); else s.appendRow(dades);
  return adminSamarretesLlista_();
}
/* ---------- samarretes: un sol sistema ----------
   Fulla «Samarretes» (una fila per participant): Codi, Nom, Talla (buida = sense assignar | XS..XXL), Quantitat,
   Preu unitari, Estat pagament, Estat comanda (Pendent / Encarregada = pendent d'entrega; Entregada), Observacions.
   La talla i l'estat s'editen des de la fitxa del participant. Assignar NO toca Estat pagament, Preu ni Pagaments. */
const TALLES_ = ['XS', 'S', 'M', 'L', 'XL', 'XXL'];
const ESTATS_TALLA_ = ["Pendent d'entrega", 'Entregada'];
const SAM_CAPS_ = ['Codi', 'Nom', 'Talla', 'Quantitat', 'Preu unitari', 'Estat pagament', 'Estat comanda', 'Observacions'];
function estatTalla_(comanda) { return String(comanda || '') === 'Entregada' ? 'Entregada' : ESTATS_TALLA_[0]; }
function samAnul_(f) { return f[3] !== '' && f[3] !== null && Number(f[3]) <= 0; }   // comanda anul·lada: quantitat 0
function samMapa_() {
  const m = {};
  fullaOCrea_('Samarretes', SAM_CAPS_).getDataRange().getValues().slice(1).forEach(function (f) {
    const k = String(f[0] || '');
    if (k && !(k in m)) m[k] = { talla: String(f[2] || ''), estat: estatTalla_(f[6]), anul: samAnul_(f) };
  });
  return m;
}
function participantPerCodi_(codi) {
  return participants_().filter(function (p) { return p.codi === codi; })[0] || null;
}
function adminTallaGet_(r) {
  const part = participantPerCodi_(String(r.codi || '').trim());
  if (!part) return { ok: false, error: 'Participant no trobat' };
  const t = samMapa_()[part.codi] || { talla: '', estat: ESTATS_TALLA_[0] };
  return { ok: true, codi: part.codi, talla: t.talla, estat: t.estat };
}
function adminTallaGuardar_(r) {
  const part = participantPerCodi_(String(r.codi || '').trim());
  if (!part) return { ok: false, error: 'Participant no trobat' };
  const talla = String(r.talla || '').trim().toUpperCase();
  if (talla && TALLES_.indexOf(talla) < 0) return { ok: false, error: 'Talla no vàlida' };
  const estat = String(r.estat || '').trim();
  if (ESTATS_TALLA_.indexOf(estat) < 0) return { ok: false, error: 'Estat no vàlid' };
  if (!talla && estat === 'Entregada') return { ok: false, error: 'No es pot marcar entregada sense talla' };
  const s = fullaOCrea_('Samarretes', SAM_CAPS_);
  const v = s.getDataRange().getValues();
  let fila = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === part.codi) { fila = i + 1; break; }
  if (fila && samAnul_(v[fila - 1])) return { ok: false, error: 'Comanda anul·lada (quantitat 0): posa-hi quantitat abans de canviar la talla' };
  if (!fila) {
    if (talla) s.appendRow([part.codi, part.nom, talla, 1, '', '', estat === 'Entregada' ? 'Entregada' : 'Pendent', '']);
  } else {
    const f = v[fila - 1];
    const quant = Number(f[3]) > 0 ? Number(f[3]) : (talla ? 1 : 0);   // no toca una quantitat ja existent
    const comanda = estatTalla_(f[6]) === estat ? String(f[6]) : (estat === 'Entregada' ? 'Entregada' : 'Pendent');
    s.getRange(fila, 2).setValue(part.nom);
    s.getRange(fila, 3).setValue(talla);
    s.getRange(fila, 4).setValue(quant);
    s.getRange(fila, 7).setValue(comanda);
  }
  return { ok: true, codi: part.codi, talla: talla, estat: estat };
}
function adminTallesResum_() {
  const mapa = samMapa_();
  const resum = { XS: 0, S: 0, M: 0, L: 0, XL: 0, XXL: 0 };
  const sense = [], pendents = [], entregades = [];
  participants_().forEach(function (p) {
    const t = mapa[p.codi];
    if (t && t.anul) return;   // comanda anul·lada: no compta
    if (!t || !(t.talla in resum)) { sense.push({ codi: p.codi, nom: p.nom, talla: '' }); return; }
    resum[t.talla]++;
    const fila = { codi: p.codi, nom: p.nom, talla: t.talla };
    if (t.estat === 'Entregada') entregades.push(fila); else pendents.push(fila);
  });
  const perNom = function (a, b) { return a.nom.localeCompare(b.nom, 'ca'); };
  return { ok: true, talles: resum, senseTalla: sense.length, senseLlista: sense.sort(perNom),
           pendents: pendents.sort(perNom), entregades: entregades.sort(perNom) };
}
function adminPagamentsLlista_() {
  const s = fullaOCrea_('Pagaments', ['Data', 'Codi', 'Nom', 'Concepte', 'Import', 'Mètode', 'Observacions']);
  const llista = s.getDataRange().getValues().slice(1).filter(function (f) { return f[1]; }).map(function (f) {
    return { data: new Date(f[0]).toISOString(), codi: String(f[1]), nom: String(f[2] || ''), concepte: String(f[3] || ''), import: Number(f[4]) || 0, metode: String(f[5] || '') };
  });
  return { ok: true, llista: llista.reverse().slice(0, 200) };
}
function pagatSet_(codi, valor) {
  const s = sheet_('Participants'), files = s.getDataRange().getValues();
  for (let i = 1; i < files.length; i++) if (String(files[i][0]) === codi) { s.getRange(i + 1, 5).setValue(valor === undefined ? true : !!valor); return true; }
  return false;
}
// Registre de pagaments: cada cobrament o rectificació és una fila nova; mai s'edita ni s'esborra.
const PAG_CAPS_ = ['Data', 'Codi', 'Nom', 'Concepte', 'Import', 'Mètode', 'Observacions', 'Tipus'];
function pagamentRegistra_(codi, nom, concepte, imp, metode, tipus, motiu) {
  const s = fullaOCrea_('Pagaments', PAG_CAPS_);
  if (s.getRange(1, PAG_CAPS_.length).getValue() !== PAG_CAPS_[PAG_CAPS_.length - 1]) s.getRange(1, PAG_CAPS_.length).setValue(PAG_CAPS_[PAG_CAPS_.length - 1]);
  s.appendRow([new Date(), codi, netejaText_(nom, 60), netejaText_(concepte, 60), imp, netejaText_(metode || '', 20), netejaText_(motiu || '', 200), tipus]);
}
function adminPagamentAfegir_(r) {
  const codi = String(r.codi || '').trim();
  const part = participants_().filter(function (p) { return p.codi === codi; })[0];
  if (!part) return { ok: false, error: 'Participant no trobat' };
  if (part.pagat) return { ok: false, error: 'Ja consta com a pagat: no es duplica el cobrament' };
  const imp = Number(r.import);
  if (!(imp > 0)) return { ok: false, error: 'Import no vàlid' };
  pagamentRegistra_(codi, part.nom, String(r.concepte || 'Inscripció'), imp, String(r.metode || ''), 'Cobrament', '');
  if (r.marcaPagat) pagatSet_(codi, true);
  neteja_();
  return adminPagamentsLlista_();
}
// Cobrament confirmat a recepció: import i data queden registrats; si ja està pagat, no es duplica.
function adminCobrar_(r) {
  const codi = String(r.codi || '').trim();
  const part = participantPerCodi_(codi);
  if (!part) return { ok: false, error: 'Participant no trobat' };
  if (part.pagat) return { ok: false, error: 'Ja consta com a pagat: no es duplica el cobrament' };
  const alta = altaPerCodi_(codi);
  const imp = (r.import !== undefined && r.import !== null && String(r.import) !== '') ? Number(r.import) : (alta ? alta.tarifa : null);
  if (!(imp > 0)) return { ok: false, error: 'Import no vàlid' };
  pagamentRegistra_(codi, part.nom, 'Inscripció', imp, String(r.metode || ''), 'Cobrament', '');
  pagatSet_(codi, true);
  neteja_();
  return { ok: true, codi: codi, import: imp };
}
// Rectificació: no esborra el cobrament; afegeix una fila amb el motiu i deixa el participant com a no pagat.
function adminRectificar_(r) {
  const codi = String(r.codi || '').trim();
  const part = participantPerCodi_(codi);
  if (!part) return { ok: false, error: 'Participant no trobat' };
  if (!part.pagat) return { ok: false, error: 'No està pagat: no hi ha res a rectificar' };
  const motiu = netejaText_(r.motiu, 200);
  if (motiu.length < 3) return { ok: false, error: 'Escriu el motiu de la rectificació' };
  const ultim = pagamentsDe_(codi).filter(function (x) { return x.tipus === 'Cobrament'; }).pop();
  const imp = (r.import !== undefined && r.import !== null && String(r.import) !== '') ? Number(r.import) : (ultim ? ultim.import : null);
  if (!(imp > 0)) return { ok: false, error: 'Import no vàlid' };
  pagamentRegistra_(codi, part.nom, 'Rectificació de pagament', imp, '', 'Rectificació', motiu);
  pagatSet_(codi, false);
  neteja_();
  return { ok: true, codi: codi, import: imp };
}

/* ---------- final finalitzada: podis oficials i registre (full 'Podis') ----------
   Columnes: Lot, Data, Categoria, Pos, Dorsal, Nom, Punts, Codi
   Cada finalització crea un lot nou; el registre no s'esborra mai. */
function podis_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Podis');
  if (!s) {
    s = ss.insertSheet('Podis');
    s.appendRow(['Lot', 'Data', 'Categoria', 'Pos', 'Dorsal', 'Nom', 'Punts', 'Codi', 'FinalLot']);
  }
  return s;
}
function adminFinalFinalitza_() {
  const f = finalRanking_();
  if (!f.hiHa) return { ok: false, error: 'Encara no hi ha resultats de la final' };
  if (f.acabada) return { ok: false, error: 'La final ja està finalitzada' };
  const ara = new Date();
  const data = Utilities.formatDate(ara, 'Europe/Madrid', 'dd/MM/yyyy HH:mm');
  const lot = 'L' + Utilities.formatDate(ara, 'Europe/Madrid', 'yyyyMMddHHmmss');
  const files = [], fl = finalLot_() || 'inicial';   // FinalLot: quina final (de la pestanya Final) és aquest registre
  Object.keys(CATS).forEach(function (k) {
    f.cats[k].ordre.forEach(function (x) {
      if (x.fetes > 0) files.push([lot, data, k, x.pos, x.dorsal, x.nom, x.total, x.codi, fl]);
    });
  });
  if (files.length) {
    const s = podis_();
    s.getRange(s.getLastRow() + 1, 1, files.length, 9).setValues(files);
  }
  setCfg_('final_acabada', 'si');
  setCfg_('final_acabada_t', data);
  // avís a tots els participants amb els podis de cada categoria
  const resum = Object.keys(CATS).map(function (k) {
    const o = f.cats[k].ordre.filter(function (x) { return x.fetes > 0; }).slice(0, 3);
    return o.length ? CATS[k] + ': ' + o.map(function (x) { return x.pos + '. ' + x.nom; }).join(', ') : '';
  }).filter(Boolean).join(' · ');
  adminAvisGuardar_({ titol: 'Final finalitzada', text: resum || 'La final ja està tancada.', fixat: false });
  return finalRanking_();
}
// la final actual ja queda guardada a Podis; aquesta obre una de nova, en blanc (la anterior es conserva)
function adminFinalNova_() {
  if (!finalAcabada_()) return { ok: false, error: 'Primer has de finalitzar la final actual' };
  setCfg_('final_lot', 'L' + Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyyMMddHHmmss'));
  setCfg_('final_acabada', 'no');
  return finalRanking_();
}
// esborra una final registrada (tots els seus podis). Si és la final tancada en curs, la final queda oberta i en blanc.
function adminPodisEsborra_(r) {
  const lot = String(r.lot || '');
  const s = SpreadsheetApp.getActive().getSheetByName('Podis');
  if (!lot || !s || s.getLastRow() < 2) return { ok: false, error: 'Registre no trobat' };
  const v = s.getRange(2, 1, s.getLastRow() - 1, 9).getValues();
  let fl = '', n = 0;   // '' = registre antic sense FinalLot (no es pot relacionar amb cap final)
  for (let i = v.length - 1; i >= 0; i--) {
    if (String(v[i][0]) !== lot) continue;
    if (!fl && v[i][8]) fl = String(v[i][8]);
    s.deleteRow(i + 2); n++;
  }
  if (!n) return { ok: false, error: 'Registre no trobat' };
  // si era la final tancada en curs, es descarta i s'obre una de nova en blanc
  if (fl && fl === (finalLot_() || 'inicial') && finalAcabada_()) {
    setCfg_('final_lot', 'L' + Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyyMMddHHmmss'));
    setCfg_('final_acabada', 'no');
  }
  neteja_();
  return { ok: true, esborrats: n, final: finalRanking_() };
}
// agrupa el registre per lot (el més recent primer); només per a l'admin
function adminPodis_() {
  const s = SpreadsheetApp.getActive().getSheetByName('Podis');
  if (!s || s.getLastRow() < 2) return { ok: true, lots: [] };
  const v = s.getRange(2, 1, s.getLastRow() - 1, 8).getValues();
  const lots = {};
  v.forEach(function (x) {
    if (!x[0]) return;
    const l = String(x[0]);
    const data = x[1] instanceof Date ? Utilities.formatDate(x[1], 'Europe/Madrid', 'dd/MM/yyyy HH:mm') : String(x[1]);
    (lots[l] = lots[l] || { lot: l, data: data, files: [] }).files.push({
      cat: String(x[2]), pos: Number(x[3]), dorsal: String(x[4]), nom: String(x[5]), punts: Number(x[6]), codi: String(x[7])
    });
  });
  return { ok: true, lots: Object.keys(lots).sort().reverse().map(function (k) { return lots[k]; }) };
}

function finalPublic_() {
  const f = finalRanking_(), cats = {};   // còpia: no es modifica la memòria compartida
  Object.keys(f.cats).forEach(function (k) {
    cats[k] = { ordre: f.cats[k].ordre.map(function (x) {
      return { nom: x.nom, pos: x.pos, total: x.total, tops: x.tops, zones: x.zones, fetes: x.fetes, res: x.res, empat: x.empat, dorsal: x.dorsal };
    }) };
  });
  return Object.assign({}, f, { cats: cats });
}

function adminFinalMarcar_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  const via = Number(r.via);
  const val = r.res === 'T' || r.res === 'Z' || r.res === '0' ? r.res : '';
  if (!(via >= 1 && via <= FINAL_VIES)) return { ok: false, error: 'Via de final inexistent' };
  const fr = finalRanking_();
  let es = false;
  Object.keys(fr.cats).forEach(function (k) { fr.cats[k].llista.forEach(function (x) { if (x.codi === codi) es = true; }); });
  if (!es) return { ok: false, error: 'Aquest participant no és finalista' };
  const err = marcaFinalAdmin_(codi, via, val);
  if (err) return { ok: false, error: err };
  neteja_(['fin']); // la memòria cau de resultats ha de reflectir la marca just feta
  return finalRanking_();
}


/* ---------- equipada estricta: només TRUE ---------- */
function viaEquipadaCel_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

/* ---------- problemes reportats pels participants (organització, Novetats) ----------
   Columnes: Id, Data, Codi, Nom, Categoria, Via, Text, Llegit, Resolt */
function problemesSheet_() {
  return fullaOCrea_('Problemes', ['Id', 'Data', 'Codi', 'Nom', 'Categoria', 'Via', 'Text', 'Llegit', 'Resolt']);
}
function reportar_(r) {
  const p = codiValid_(r.codi);
  if (!p) return { ok: false, error: 'Codi no vàlid' };
  const text = netejaText_(r.text, 500);
  if (text.length < 3) return { ok: false, error: 'Explica el problema (mínim 3 lletres).' };
  const cat = netejaText_(r.categoria, 40) || 'Altres';
  const via = Number(r.via);
  problemesSheet_().appendRow(['P' + Utilities.getUuid().slice(0, 8), new Date(), p.codi, p.nom, cat,
    (via >= 1 && via <= NUM_VIES) ? via : '', text, false, false]);
  return { ok: true };
}
function adminProblemes_() {
  const llista = problemesSheet_().getDataRange().getValues().slice(1).filter(function (f) { return f[0]; })
    .map(function (f) {
      return { id: String(f[0]), data: new Date(f[1]).toISOString(), codi: String(f[2]), nom: String(f[3]), categoria: String(f[4]),
        via: f[5] === '' ? null : Number(f[5]), text: String(f[6]), llegit: viaEquipadaCel_(f[7]), resolt: viaEquipadaCel_(f[8]) };
    });
  return { ok: true, problemes: llista.reverse().slice(0, 300) };
}
function adminProblemaEstat_(r) {
  const s = problemesSheet_(), v = s.getDataRange().getValues();
  const id = String(r.id || '');
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === id) {
      if (r.llegit !== undefined && r.llegit !== null) s.getRange(i + 1, 8).setValue(!!r.llegit);
      if (r.resolt !== undefined && r.resolt !== null) s.getRange(i + 1, 9).setValue(!!r.resolt);
      neteja_();
      return { ok: true };
    }
  }
  return { ok: false, error: 'Problema inexistent' };
}

/* ---------- mapa de la paret (desat a Config, clau «mapa», en JSON) ---------- */
function mapa_() {
  const f = sheet_('Config').getDataRange().getValues().filter(function (x) { return x[0] === 'mapa'; })[0];
  if (!f || !f[1]) return null;
  try { return JSON.parse(String(f[1])); } catch (e) { return null; }
}
function mapaGuardar_(r) {
  const m = r.mapa;
  if (!m || !Array.isArray(m.r) || m.r.length !== 17) return { ok: false, error: 'Mapa no vàlid' };
  const net = {
    r: m.r.map(function (x) {
      return { id: Number(x.id), foto: x.foto === 'c' ? 'c' : 'b', x: Number(x.x), y: Number(x.y),
        lab: netejaText_(x.lab, 20), nom: netejaText_(x.nom, 40) };
    }),
    v: Array.isArray(m.v) ? m.v.slice(0, 60) : []
  };
  const json = JSON.stringify(net);
  if (json.length > 45000) return { ok: false, error: 'Mapa massa gran' };
  const s = sheet_('Config'), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === 'mapa') { s.getRange(i + 1, 2).setValue(json); neteja_(); return { ok: true }; }
  }
  s.appendRow(['mapa', json]);
  neteja_();
  return { ok: true };
}

/* ---------- perfil editat per l'organització (nom, categoria, pagat, Instagram, foto) ----------
   Primer es valida TOT; només després es modifica cap full. Amb un camp invàlid no es toca res. */
function adminPerfilGuardar_(r) {
  const codi = String(r.codi || '').trim().toUpperCase();
  const p = participants_().filter(function (x) { return x.codi === codi; })[0];
  if (!p) return { ok: false, error: 'Participant no trobat' };
  // 1) validacions (cap escriptura encara)
  if (r.cat !== undefined && r.cat !== null && !CATS[String(r.cat)]) return { ok: false, error: 'Categoria no vàlida' };
  let nom;
  if (r.nom !== undefined && r.nom !== null) {
    nom = netejaText_(r.nom, 60);
    if (nom.length < 2) return { ok: false, error: 'Escriu el nom i cognoms' };
  }
  let foto;
  if (r.foto !== undefined && r.foto !== null) {
    foto = r.foto ? urlCloud_(r.foto, 'image') : '';
    if (r.foto && !foto) return { ok: false, error: 'Foto no vàlida' };
  }
  let ig;
  if (r.instagram !== undefined && r.instagram !== null) {
    ig = String(r.instagram).trim().replace(/^https?:\/\/(www\.)?instagram\.com\//i, '').replace(/[\/?#].*$/, '').replace(/^@+/, '');
    if (ig && !/^[A-Za-z0-9._]{1,30}$/.test(ig)) return { ok: false, error: "L'usuari d'Instagram no és vàlid" };
  }
  if (r.pagat !== undefined && r.pagat !== null && typeof r.pagat !== 'boolean' && r.pagat !== 'true' && r.pagat !== 'false')
    return { ok: false, error: 'Valor de pagat no vàlid' };
  // 2) escriptures (només quan tot és vàlid)
  if (r.cat !== undefined && r.cat !== null) {
    const sp = sheet_('Participants'), vp = sp.getDataRange().getValues();
    for (let i = 1; i < vp.length; i++) if (String(vp[i][0]).toUpperCase() === codi) { sp.getRange(i + 1, 3).setValue(String(r.cat)); break; }
  }
  if (r.pagat !== undefined && r.pagat !== null) {
    const ed = adminParticipantEditar_({ codi: codi, pagat: r.pagat === true || r.pagat === 'true' });
    if (!ed.ok) return ed;
  }
  const sf = fPerfils_(), vf = sf.getDataRange().getValues();
  let fila = -1;
  for (let i = 1; i < vf.length; i++) if (String(vf[i][0]) === codi) { fila = i + 1; break; }
  if (fila > 0) {
    if (nom !== undefined) sf.getRange(fila, 2).setValue(nom);
    if (foto !== undefined) sf.getRange(fila, 3).setValue(foto);
    if (ig !== undefined) sf.getRange(fila, 4).setValue(ig);
  } else {
    sf.appendRow([codi, nom !== undefined ? nom : p.nomBase, foto || '', ig || '']);
  }
  neteja_();
  return { ok: true };
}

/* ---------- registres: altes, tarifes, cobraments i exportació per a recepció ---------- */
// Tarifes de la temporada 2026-2027 (dates de Madrid). Fora d'aquestes franges no hi ha tarifa: no s'hi pot inscriure.
const TARIFES_ = [
  { soci: true, de: '2027-01-04', a: '2027-01-10', preu: 15 },
  { soci: true, de: '2027-01-11', a: '2027-01-28', preu: 20 },
  { soci: false, de: '2027-01-04', a: '2027-01-28', preu: 35 }
];
const ALTES_CAPS_ = ['Codi', 'Data alta', 'Categoria', 'Condició', 'Tarifa', 'Edat', 'Sexe', 'Talla', 'Disponibilitat'];
function condicioSoci_(v) {
  const s = String(v || '').trim();
  if (s === 'Soci') return true;
  if (s === 'No soci') return false;
  return null;
}
function dataMadrid_() { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd'); }
function tarifaPer_(soci, dia) {
  dia = dia || dataMadrid_();
  // inscripció oberta abans del 4 de gener: s'aplica la tarifa d'inici; tancada després del 28
  if (dia < TARIFES_[0].de) dia = TARIFES_[0].de;
  const franja = TARIFES_.filter(function (t) { return t.soci === !!soci && dia >= t.de && dia <= t.a; })[0];
  return franja ? franja.preu : null;
}
function altaRegistra_(codi, cat, soci, tarifa, extra) {
  extra = extra || {};
  fullaOCrea_('Altes', ALTES_CAPS_).appendRow([codi, new Date().toISOString(), cat, soci ? 'Soci' : 'No soci', tarifa === null ? '' : tarifa,
    extra.edat || '', extra.sexe || '', extra.talla || '', extra.disponibilitat || '']);
}
function altesFulla_() {
  return fullaOCrea_('Altes', ALTES_CAPS_).getDataRange().getValues().slice(1).filter(function (f) { return f[0]; }).map(function (f) {
    return { codi: String(f[0]), data: String(f[1]), cat: String(f[2]), soci: String(f[3]), tarifa: (f[4] === '' || f[4] === null) ? null : Number(f[4]),
      edat: f[5] === '' || f[5] === undefined ? '' : Number(f[5]), sexe: String(f[6] || ''), talla: String(f[7] || ''), disponibilitat: String(f[8] || '') };
  });
}
function altaPerCodi_(codi) {
  return altesFulla_().filter(function (a) { return a.codi === codi; })[0] || null;
}
function pagamentsFulla_() {
  return fullaOCrea_('Pagaments', PAG_CAPS_).getDataRange().getValues().slice(1).filter(function (f) { return f[1]; }).map(function (f) {
    // files sense Tipus són cobraments anteriors a aquest registre: no s'inventa res
    return { data: f[0], codi: String(f[1]), nom: String(f[2] || ''), concepte: String(f[3] || ''), import: Number(f[4]) || 0, metode: String(f[5] || ''), motiu: String(f[6] || ''), tipus: String(f[7] || '') };
  });
}
function pagamentsDe_(codi) {
  return pagamentsFulla_().filter(function (p) { return p.codi === codi; }).map(function (p) {
    return Object.assign({}, p, { tipus: p.tipus || 'Cobrament' });
  });
}
function adminRegistres_() {
  const parts = participants_();
  const altes = {};
  altesFulla_().forEach(function (a) { altes[a.codi] = a; });
  const pagaments = pagamentsFulla_();
  const pagPer = {};
  pagaments.forEach(function (p) { (pagPer[p.codi] = pagPer[p.codi] || []).push(p); });
  const sam = fullaOCrea_('Samarretes', SAM_CAPS_).getDataRange().getValues().slice(1).filter(function (f) { return f[0]; });
  const samPer = {};
  sam.forEach(function (f) { if (!(String(f[0]) in samPer)) samPer[String(f[0])] = f; });
  const fmt = function (d) { return Utilities.formatDate(new Date(d), 'Europe/Madrid', 'dd/MM/yyyy HH:mm'); };
  const dataAlta = function (a) { return a ? Utilities.formatDate(new Date(a.data), 'Europe/Madrid', 'dd/MM/yyyy') : ''; };

  let nPagats = 0, nSocis = 0, nNoSocis = 0, nSenseCond = 0, cobratTotal = 0, pendentTarifa = 0, reserves = 0, entregades = 0;
  const inscripcions = parts.map(function (p, i) {
    const a = altes[p.codi] || null, pags = pagPer[p.codi] || [];
    const cobrat = pags.reduce(function (s, x) { return s + (x.tipus === 'Rectificació' ? -x.import : x.import); }, 0);
    const cobs = pags.filter(function (x) { return x.tipus !== 'Rectificació'; });
    const ultim = cobs[cobs.length - 1];
    const f = samPer[p.codi];
    const anul = f ? samAnul_(f) : false;
    const talla = f && !anul ? String(f[2] || '') : '';
    const estat = talla ? estatTalla_(f[6]) : '';
    if (p.pagat) nPagats++;
    if (a && a.soci === 'Soci') nSocis++;
    if (a && a.soci === 'No soci') nNoSocis++;
    if (!a) nSenseCond++;
    if (talla && !p.pagat) reserves++;
    if (estat === 'Entregada') entregades++;
    cobratTotal += cobrat;
    if (!p.pagat && a && a.tarifa !== null) pendentTarifa += a.tarifa;
    return [i + 1, p.nom, CATS[p.cat] || p.cat, a ? dataAlta(a) : 'Anterior (sense registre)', a ? a.soci : 'Sense registrar',
      a && a.tarifa !== null ? a.tarifa : '', a ? a.edat : '', a ? a.sexe : '', p.pagat ? 'Sí' : 'No', cobrat, ultim ? fmt(ultim.data) : '',
      talla, talla && !p.pagat ? 'Sí' : '', estat, a ? a.disponibilitat : ''];
  });
  const pagamentsRows = pagaments.map(function (p) {
    return [fmt(p.data), p.nom, p.concepte, p.import, p.metode, p.tipus || 'Cobrament (anterior)', p.motiu];
  });
  const samRows = sam.filter(function (f) { return Number(f[3]) > 0; }).map(function (f) {
    return [String(f[1] || ''), String(f[2] || '') || 'Sense assignar', Number(f[3]), estatTalla_(f[6])];
  });
  const perTalla = {};
  TALLES_.concat(['Sense assignar']).forEach(function (t) { perTalla[t] = 0; });
  sam.filter(function (f) { return Number(f[3]) > 0; }).forEach(function (f) {
    const t = String(f[2] || '') || 'Sense assignar';
    perTalla[t] = (perTalla[t] || 0) + Number(f[3]);
  });
  const samTotal = Object.keys(perTalla).reduce(function (s, t) { return s + perTalla[t]; }, 0);
  const samProveidor = Object.keys(perTalla).map(function (t) { return [t, perTalla[t]]; });
  samProveidor.push(['Total', samTotal]);

  const resum = [
    ['Data d\'exportació', fmt(new Date())],
    ['Participants', parts.length],
    ['Pagats', nPagats],
    ['Pendents de pagament', parts.length - nPagats],
    ['Socis', nSocis],
    ['No socis', nNoSocis],
    ['Sense condició registrada (anteriors)', nSenseCond],
    ['Cobrat total (€)', cobratTotal],
    ['Tarifa pendent de cobrar (€)', pendentTarifa],
    ['Samarretes (unitats)', samTotal],
    ['Reserves (talla sense pagament)', reserves],
    ['Samarretes entregades', entregades]
  ];
  return { ok: true, fulls: {
    'Resum': { cols: ['Concepte', 'Valor'], rows: resum },
    'Inscripcions': { cols: ['Nº', 'Nom', 'Categoria', 'Data alta', 'Condició de soci', 'Tarifa (€)', 'Edat', 'Sexe', 'Pagat', 'Import cobrat (€)', 'Data cobrament', 'Talla', 'Reserva', 'Entrega', 'Disponibilitat de talla'], rows: inscripcions },
    'Pagaments': { cols: ['Data', 'Nom', 'Concepte', 'Import (€)', 'Mètode', 'Tipus', 'Motiu'], rows: pagamentsRows },
    'Samarretes': { cols: ['Nom', 'Talla', 'Quantitat', 'Estat comanda'], rows: samRows },
    'Samarretes proveïdor': { cols: ['Talla', 'Quantitat'], rows: samProveidor }
  } };
}
