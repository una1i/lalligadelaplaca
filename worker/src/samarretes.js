// Samarretes: només la talla i si està entregada o no. El pagament és el de la inscripció.
import { autoritza } from './recepcio.js';

export const TALLES = ['XS', 'S', 'M', 'L', 'XL', 'XXL'];

export async function guardaTalla(db, pin, codi, talla, entregada) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const t = String(talla || '').trim().toUpperCase();
  if (!TALLES.includes(t)) return { ok: false, error: 'Talla no vàlida' };
  const ent = entregada ? 1 : 0;
  const p = await db.prepare('SELECT codi FROM participants WHERE codi = ?').bind(codi).first();
  if (!p) return { ok: false, error: 'Participant no trobat' };
  await db.prepare(`INSERT INTO samarretes (participant, talla, entregada) VALUES (?, ?, ?)
      ON CONFLICT(participant) DO UPDATE SET talla = excluded.talla, entregada = excluded.entregada`)
    .bind(codi, t, ent).run();
  return { ok: true };
}

// Recompte de samarretes per talla, per al proveïdor (sense preus).
export async function resumProveidor(db, pin) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const r = await db.prepare('SELECT talla, COUNT(*) AS quantitat FROM samarretes GROUP BY talla ORDER BY talla').all();
  return { ok: true, talles: r.results };
}
