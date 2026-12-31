import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { DatabaseSync } from 'node:sqlite';
import { classificacio } from '../src/classificacio.js';
import { guardaTalla, resumProveidor } from '../src/samarretes.js';
import { hashPin } from '../src/recepcio.js';

function adaptaD1(raw) {
  return { prepare(sql) { const st = raw.prepare(sql); let a = []; const o = {
    bind(...x) { a = x; return o; }, first: async () => st.get(...a) ?? null,
    all: async () => ({ results: st.all(...a) }), run: async () => { const i = st.run(...a); return { meta: { changes: Number(i.changes) } }; } }; return o; } };
}
async function base() {
  const raw = new DatabaseSync(':memory:');
  raw.exec(readFileSync(new URL('../schema.sql', import.meta.url), 'utf8'));
  raw.prepare("INSERT INTO config VALUES ('pin_sal','s'), ('pin_hash', ?), ('preu_samarreta','12')").run(await hashPin('1234', 's'));
  const ins = raw.prepare("INSERT INTO participants (codi,nom,cognoms,edat,sexe,soci,categoria,tarifa,pagat,creat_el) VALUES (?,?,?,30,'F',1,'ABS_F',15,?,'x')");
  ins.run('A1','Ana','X',1); ins.run('B2','Bea','X',1); ins.run('C3','Cora','X',1); ins.run('D4','Dani','X',0);
  raw.exec("INSERT INTO vies (num,nom,equipada,token) VALUES (1,'v1',1,'t1'),(2,'v2',1,'t2')");
  const e = raw.prepare('INSERT INTO encadenaments VALUES (?,?,?)');
  e.run('A1',1,'2027-01-06T10:00'); e.run('A1',2,'2027-01-07T10:00');   // 2 vies, última a les 07
  e.run('B2',1,'2027-01-06T09:00'); e.run('B2',2,'2027-01-06T11:00');   // 2 vies, última a les 06 11:00
  e.run('C3',1,'2027-01-08T10:00');                                       // 1 via
  e.run('D4',1,'2027-01-01T10:00');                                       // no pagat: fora
  return { db: adaptaD1(raw), raw };
}

test('classificació: més vies primer; en empat guanya qui hi arriba abans', async () => {
  const { db } = await base();
  const r = await classificacio(db, 'C3');
  const llista = r.cats.ABS_F;
  assert.deepEqual(llista.map(x => x.codi), ['B2', 'A1', 'C3']);
  assert.equal(llista[0].pos, 1); assert.equal(llista[2].jo, true);
});
test('els no pagats no apareixen a la classificació', async () => {
  const { db } = await base();
  const r = await classificacio(db, 'X');
  assert.equal(r.cats.ABS_F.some(x => x.codi === 'D4'), false);
});
test('una talla es guarda una sola vegada per participant', async () => {
  const { db, raw } = await base();
  assert.equal((await guardaTalla(db, '1234', 'A1', 'M', "Pendent d'entrega")).ok, true);
  assert.equal((await guardaTalla(db, '1234', 'A1', 'L', "Pendent d'entrega")).ok, true);
  assert.equal(raw.prepare("SELECT COUNT(*) AS n FROM samarretes WHERE participant='A1'").get().n, 1);
  assert.equal(raw.prepare("SELECT talla FROM samarretes WHERE participant='A1'").get().talla, 'L');
});
test('no es pot entregar una samarreta sense talla, ni amb talla no vàlida', async () => {
  const { db } = await base();
  assert.equal((await guardaTalla(db, '1234', 'B2', '', 'Entregada')).ok, false);
  assert.equal((await guardaTalla(db, '1234', 'B2', 'XXXL', "Pendent d'entrega")).ok, false);
});
test('el resum per al proveïdor suma per talla i ignora les anul·lades', async () => {
  const { db, raw } = await base();
  await guardaTalla(db, '1234', 'A1', 'M', "Pendent d'entrega");
  await guardaTalla(db, '1234', 'B2', 'M', "Pendent d'entrega");
  await guardaTalla(db, '1234', 'C3', 'L', "Pendent d'entrega");
  raw.exec("UPDATE samarretes SET quantitat = 0 WHERE participant = 'C3'");
  const r = await resumProveidor(db, '1234');
  assert.deepEqual(r.talles.map(t => [t.talla, t.quantitat]), [['M', 2]]);
});
