// Accions del participant. `db` és una connexió amb .prepare(sql).bind(...).first/all/run (D1).
// Cada escriptura és una sola sentència SQL amb clau primària: un QR repetit o dues peticions
// simultànies no creen registres dobles.

export async function inici(db, codi) {
  const p = await db.prepare('SELECT codi, nom, categoria FROM participants WHERE codi = ?').bind(codi).first();
  if (!p) return { ok: false, error: 'Codi no vàlid' };
  const fetes = await db.prepare('SELECT via FROM encadenaments WHERE participant = ? ORDER BY via').bind(codi).all();
  const vies = await db.prepare('SELECT num, nom, equipada FROM vies ORDER BY num').all();
  return { ok: true, nom: p.nom, categoria: p.categoria, fetes: fetes.results.map(r => r.via), vies: vies.results };
}

// Encadenar una via amb el QR físic: el token ha de coincidir amb el de la via.
export async function marcar(db, codi, via, token, quan) {
  const v = await db.prepare('SELECT num, equipada, token FROM vies WHERE num = ?').bind(via).first();
  if (!v) return { ok: false, error: 'Via no existent' };
  if (!v.equipada) return { ok: false, error: 'La via encara no està equipada' };
  if (v.token !== token) return { ok: false, error: 'QR no vàlid' };
  const r = await db.prepare('INSERT OR IGNORE INTO encadenaments (participant, via, quan) VALUES (?, ?, ?)')
    .bind(codi, via, quan).run();
  return { ok: true, duplicada: r.meta ? r.meta.changes === 0 : false };
}

export async function anular(db, codi, via) {
  await db.prepare('DELETE FROM encadenaments WHERE participant = ? AND via = ?').bind(codi, via).run();
  return { ok: true };
}
