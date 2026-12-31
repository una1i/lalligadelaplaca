import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { DatabaseSync } from 'node:sqlite';
import { inici, marcar, anular } from '../src/participant.js';

// Adaptador que dona la mateixa forma que D1 sobre node:sqlite (només per a proves locals).
function adaptaD1(raw) {
  return {
    prepare(sql) {
      const st = raw.prepare(sql);
      let args = [];
      const o = {
        bind(...a) { args = a; return o; },
        first: async () => st.get(...args) ?? null,
        all: async () => ({ results: st.all(...args) }),
        run: async () => { const info = st.run(...args); return { meta: { changes: Number(info.changes) } }; },
      };
      return o;
    },
  };
}
function novaBase() {
  const raw = new DatabaseSync(':memory:');
  raw.exec(readFileSync(new URL('../schema.sql', import.meta.url), 'utf8'));
  raw.exec("INSERT INTO participants (codi,nom,cognoms,edat,sexe,soci,categoria,tarifa,creat_el) VALUES ('AB12','Laia','Prova',30,'F',1,'ABS_F',15,'2027-01-05')");
  raw.exec("INSERT INTO vies (num,nom,equipada,token) VALUES (1,'Via 1',1,'tokA'), (2,'Via 2',0,'tokB')");
  return { db: adaptaD1(raw), raw };
}

test('inici retorna el participant i les vies encadenades', async () => {
  const { db, raw } = novaBase();
  raw.exec("INSERT INTO encadenaments VALUES ('AB12',1,'2027-01-06')");
  const r = await inici(db, 'AB12');
  assert.equal(r.ok, true);
  assert.deepEqual(r.fetes, [1]);
  assert.equal(r.categoria, 'ABS_F');
});

test('codi inexistent es rebutja', async () => {
  const { db } = novaBase();
  assert.equal((await inici(db, 'ZZ99')).ok, false);
});

test('marcar amb el QR correcte encadena la via', async () => {
  const { db } = novaBase();
  const r = await marcar(db, 'AB12', 1, 'tokA', '2027-01-06');
  assert.equal(r.ok, true);
  assert.equal(r.duplicada, false);
});

test('un QR repetit no crea un segon registre', async () => {
  const { db, raw } = novaBase();
  await marcar(db, 'AB12', 1, 'tokA', '2027-01-06');
  const segon = await marcar(db, 'AB12', 1, 'tokA', '2027-01-06');
  assert.equal(segon.duplicada, true);
  assert.equal(raw.prepare("SELECT COUNT(*) AS n FROM encadenaments WHERE participant='AB12' AND via=1").get().n, 1);
});

test('token incorrecte o via no equipada es rebutgen', async () => {
  const { db } = novaBase();
  assert.equal((await marcar(db, 'AB12', 1, 'malament', 'x')).ok, false);
  assert.equal((await marcar(db, 'AB12', 2, 'tokB', 'x')).ok, false);
});

test('anular elimina l encadenament', async () => {
  const { db, raw } = novaBase();
  await marcar(db, 'AB12', 1, 'tokA', 'x');
  await anular(db, 'AB12', 1);
  assert.equal(raw.prepare("SELECT COUNT(*) AS n FROM encadenaments").get().n, 0);
});
