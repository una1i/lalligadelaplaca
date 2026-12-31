// Classificació per categoria: només participants pagats.
// Ordre: més vies primer; en empat, qui va arribar abans al seu total (data de l'última via).
export async function classificacio(db, codi) {
  const r = await db.prepare(`
    SELECT p.codi, p.nom, p.categoria,
           COUNT(e.via) AS vies,
           MAX(e.quan) AS ultima
    FROM participants p
    LEFT JOIN encadenaments e ON e.participant = p.codi
    WHERE p.pagat = 1
    GROUP BY p.codi, p.nom, p.categoria`).all();
  const cats = {};
  for (const f of r.results) {
    (cats[f.categoria] ||= []).push({
      codi: f.codi, nom: f.nom, vies: f.vies, hora: f.ultima || '', jo: f.codi === codi,
    });
  }
  for (const k of Object.keys(cats)) {
    cats[k].sort((a, b) => (b.vies - a.vies) || (a.hora < b.hora ? -1 : a.hora > b.hora ? 1 : 0));
    cats[k].forEach((x, i) => { x.pos = i + 1; });
  }
  return { ok: true, cats };
}
