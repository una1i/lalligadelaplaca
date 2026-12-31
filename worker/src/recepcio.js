// Accions de recepció. Totes passen per `autoritza`: el PIN es comprova al servidor
// contra un hash guardat a `config` (mai el PIN en clar).
import { categoriaAutomatica } from './categories.js';

export async function hashPin(pin, sal) {
  const data = new TextEncoder().encode(sal + ':' + String(pin));
  const buf = await crypto.subtle.digest('SHA-256', data);
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}

export async function autoritza(db, pin) {
  const sal = await db.prepare("SELECT valor FROM config WHERE clau = 'pin_sal'").first();
  const h = await db.prepare("SELECT valor FROM config WHERE clau = 'pin_hash'").first();
  if (!sal || !h || !pin) return false;
  return (await hashPin(pin, sal.valor)) === h.valor;
}

// Tarifes confirmades: socis 15 € (4–10 gener), 20 € (11–28 gener); no socis 35 € (4–28 gener).
const TARIFES = [
  { soci: 1, de: '2027-01-04', a: '2027-01-10', preu: 15 },
  { soci: 1, de: '2027-01-11', a: '2027-01-28', preu: 20 },
  { soci: 0, de: '2027-01-04', a: '2027-01-28', preu: 35 },
];
export function tarifaPer(soci, dia) {
  const t = TARIFES.find(x => x.soci === (soci ? 1 : 0) && dia >= x.de && dia <= x.a);
  return t ? t.preu : null;
}

const CODI_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
function nouCodi() {
  const b = crypto.getRandomValues(new Uint8Array(6));
  return [...b].map(x => CODI_CHARS[x % CODI_CHARS.length]).join('');
}

export async function crearParticipant(db, pin, d, dia) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const nom = String(d.nom || '').trim(), cognoms = String(d.cognoms || '').trim();
  if (nom.length < 2 || cognoms.length < 2) return { ok: false, error: 'Nom i cognoms obligatoris' };
  const edat = Number(d.edat), sexe = d.sexe, soci = d.soci ? 1 : 0;
  let categoria;
  try { categoria = categoriaAutomatica(edat, sexe); } catch (e) { return { ok: false, error: e.message }; }
  const tarifa = tarifaPer(soci, dia);
  if (tarifa === null) return { ok: false, error: 'Inscripcions tancades per a aquesta data' };
  const dup = await db.prepare('SELECT codi FROM participants WHERE lower(nom) = lower(?) AND lower(cognoms) = lower(?)').bind(nom, cognoms).first();
  if (dup) return { ok: false, error: 'Ja hi ha un participant amb aquest nom' };
  for (let i = 0; i < 5; i++) {               // codi aleatori; si xoca, es torna a provar
    const codi = nouCodi();
    try {
      await db.prepare(`INSERT INTO participants (codi,nom,cognoms,edat,sexe,soci,categoria,tarifa,creat_el)
        VALUES (?,?,?,?,?,?,?,?,?)`).bind(codi, nom, cognoms, edat, sexe, soci, categoria, tarifa, dia).run();
      return { ok: true, codi, categoria, tarifa };
    } catch (e) {
      if (!/UNIQUE/.test(String(e.message)) || /lower|nom/.test(String(e.message))) throw e;
    }
  }
  return { ok: false, error: 'No s\'ha pogut generar un codi, torna-ho a provar' };
}

// Cobrament: només si el participant encara no està pagat. Una sola sentència decideix el
// guanyador: dues peticions simultànies no poden cobrar dos cops.
export async function cobrar(db, pin, codi, importe, metode, quan) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const r = await db.prepare('UPDATE participants SET pagat = 1 WHERE codi = ? AND pagat = 0').bind(codi).run();
  if (!r.meta || r.meta.changes !== 1) return { ok: false, error: 'Ja està pagat (no es duplica)' };
  await db.prepare(`INSERT INTO pagaments (participant,quan,concepte,import,metode,tipus) VALUES (?,?,?,?,?,'Cobrament')`)
    .bind(codi, quan, 'Inscripció', importe, metode || '').run();
  return { ok: true };
}

export async function rectificar(db, pin, codi, importe, motiu, quan) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  if (!motiu || String(motiu).trim().length < 3) return { ok: false, error: 'Cal un motiu de com a mínim 3 caràcters' };
  const r = await db.prepare('UPDATE participants SET pagat = 0 WHERE codi = ? AND pagat = 1').bind(codi).run();
  if (!r.meta || r.meta.changes !== 1) return { ok: false, error: 'No està pagat' };
  await db.prepare(`INSERT INTO pagaments (participant,quan,concepte,import,metode,tipus,observacions) VALUES (?,?,?,?,'','Rectificació',?)`)
    .bind(codi, quan, 'Rectificació', -Math.abs(importe), String(motiu).trim()).run();
  return { ok: true };
}

export async function llista(db, pin) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const r = await db.prepare('SELECT codi,nom,cognoms,categoria,pagat FROM participants ORDER BY lower(nom)').all();
  return { ok: true, llista: r.results };
}
