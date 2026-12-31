// Samarretes: talla per participant (una fila), estat d'entrega i resum per al proveïdor.
// Les accions d'escriptura passen per la recepció (PIN).
import { autoritza } from './recepcio.js';

export const TALLES = ['XS', 'S', 'M', 'L', 'XL', 'XXL'];
export const ESTATS_TALLA = ["Pendent d'entrega", 'Entregada'];

export async function guardaTalla(db, pin, codi, talla, estat) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const t = String(talla || '').trim().toUpperCase();
  if (t && !TALLES.includes(t)) return { ok: false, error: 'Talla no vàlida' };
  if (!ESTATS_TALLA.includes(estat)) return { ok: false, error: 'Estat no vàlid' };
  if (!t && estat === 'Entregada') return { ok: false, error: 'No es pot marcar entregada sense talla' };
  const p = await db.prepare('SELECT codi FROM participants WHERE codi = ?').bind(codi).first();
  if (!p) return { ok: false, error: 'Participant no trobat' };
  const preu = await db.prepare("SELECT valor FROM config WHERE clau = 'preu_samarreta'").first();
  if (!preu) return { ok: false, error: 'Preu de la samarreta no configurat' };
  // una sola fila per participant; si ja existeix, només s'actualitza la talla i l'estat
  await db.prepare(`INSERT INTO samarretes (participant, talla, quantitat, preu, estat_pagament, estat_comanda)
      VALUES (?, ?, 1, ?, 'Pendent', ?)
      ON CONFLICT(participant) DO UPDATE SET talla = excluded.talla, estat_comanda = excluded.estat_comanda`)
    .bind(codi, t, Number(preu.valor), estat).run();
  return { ok: true };
}

// Resum per talla: no compta les comandes anul·lades (quantitat 0).
export async function resumProveidor(db, pin) {
  if (!(await autoritza(db, pin))) return { ok: false, error: 'PIN incorrecte' };
  const r = await db.prepare(`SELECT talla, SUM(quantitat) AS quantitat, SUM(quantitat * preu) AS total
      FROM samarretes WHERE quantitat > 0 GROUP BY talla ORDER BY talla`).all();
  return { ok: true, talles: r.results };
}
