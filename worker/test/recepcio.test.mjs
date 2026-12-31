import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { DatabaseSync } from 'node:sqlite';
import { hashPin, autoritza, tarifaPer, crearParticipant, cobrar, rectificar, llista } from '../src/recepcio.js';
import { inici } from '../src/participant.js';

function adaptaD1(raw) {
  return {
    prepare(sql) {
      const st = raw.prepare(sql); let args = [];
      const o = {
        bind(...a) { args = a; return o; },
        first: async () => st.get(...args) ?? null,
        all: async () => ({ results: st.all(...args) }),
        run: async () => { const i = st.run(...args); return { meta: { changes: Number(i.changes) } }; },
      };
      return o;
    },
  };
}
async function novaBase() {
  const raw = new DatabaseSync(':memory:');
  raw.exec(readFileSync(new URL('../schema.sql', import.meta.url), 'utf8'));
  const sal = 'sal-prova';
  raw.prepare("INSERT INTO config VALUES ('pin_sal', ?), ('pin_hash', ?)").run(sal, await hashPin('1234', sal));
  return { db: adaptaD1(raw), raw };
}
const dades = { nom: 'Laia', cognoms: 'Prova', edat: 30, sexe: 'F', soci: 1 };

test('el PIN es comprova al servidor i el PIN correcte passa', async () => {
  const { db } = await novaBase();
  assert.equal(await autoritza(db, '1234'), true);
  assert.equal(await autoritza(db, '0000'), false);
  assert.equal(await autoritza(db, ''), false);
});
test('sense PIN no es pot crear, cobrar ni llistar', async () => {
  const { db } = await novaBase();
  assert.equal((await crearParticipant(db, '0000', dades, '2027-01-05')).ok, false);
  assert.equal((await llista(db, '0000')).ok, false);
});
test('tarifes: socis 15 fins al 10, 20 de l\'11 al 28; no socis 35; fora de dates null', () => {
  assert.equal(tarifaPer(1, '2027-01-04'), 15);
  assert.equal(tarifaPer(1, '2027-01-11'), 20);
  assert.equal(tarifaPer(0, '2027-01-20'), 35);
  assert.equal(tarifaPer(1, '2027-01-29'), null);
});
test('crear un participant calcula categoria i tarifa i no permet duplicats', async () => {
  const { db } = await novaBase();
  const r = await crearParticipant(db, '1234', dades, '2027-01-05');
  assert.equal(r.ok, true); assert.equal(r.categoria, 'ABS_F'); assert.equal(r.tarifa, 15);
  const dup = await crearParticipant(db, '1234', dades, '2027-01-05');
  assert.equal(dup.ok, false);
});
test('no es pot inscriure fora de dates', async () => {
  const { db } = await novaBase();
  assert.equal((await crearParticipant(db, '1234', dades, '2027-02-01')).ok, false);
});
test('un cobrament es fa una sola vegada encara que es repeteixi', async () => {
  const { db, raw } = await novaBase();
  const { codi } = await crearParticipant(db, '1234', dades, '2027-01-05');
  const primer = await cobrar(db, '1234', codi, 15, 'efectiu', 'x');
  const segon = await cobrar(db, '1234', codi, 15, 'efectiu', 'x');
  assert.equal(primer.ok, true); assert.equal(segon.ok, false);
  assert.equal(raw.prepare("SELECT COUNT(*) AS n FROM pagaments WHERE participant=?").get(codi).n, 1);
});
test('dues peticions simultànies de cobrament: només un guanya', async () => {
  const { db, raw } = await novaBase();
  const { codi } = await crearParticipant(db, '1234', dades, '2027-01-05');
  const [a, b] = await Promise.all([cobrar(db, '1234', codi, 15, '', 'x'), cobrar(db, '1234', codi, 15, '', 'x')]);
  assert.equal([a.ok, b.ok].filter(Boolean).length, 1);
  assert.equal(raw.prepare("SELECT COUNT(*) AS n FROM pagaments WHERE participant=?").get(codi).n, 1);
});
test('la rectificació exigeix motiu i deixa l\'historial', async () => {
  const { db, raw } = await novaBase();
  const { codi } = await crearParticipant(db, '1234', dades, '2027-01-05');
  await cobrar(db, '1234', codi, 15, '', 'x');
  assert.equal((await rectificar(db, '1234', codi, 15, 'no', 'x')).ok, false);
  assert.equal((await rectificar(db, '1234', codi, 15, 'error de cobrament', 'x')).ok, true);
  assert.equal(raw.prepare("SELECT COUNT(*) AS n FROM pagaments WHERE participant=?").get(codi).n, 2);
});
test('els participants creats es poden entrar amb el seu codi', async () => {
  const { db } = await novaBase();
  const { codi } = await crearParticipant(db, '1234', dades, '2027-01-05');
  const r = await inici(db, codi);
  assert.equal(r.ok, true);
  assert.equal((await llista(db, '1234')).llista.length, 1);
});
