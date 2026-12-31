import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { DatabaseSync } from 'node:sqlite';
import { gestiona } from '../src/index.js';
import { hashPin } from '../src/recepcio.js';

function adaptaD1(raw) {
  return { prepare(sql) { const st = raw.prepare(sql); let a = []; const o = {
    bind(...x) { a = x; return o; }, first: async () => st.get(...a) ?? null,
    all: async () => ({ results: st.all(...a) }), run: async () => { const i = st.run(...a); return { meta: { changes: Number(i.changes) } }; } }; return o; } };
}
async function entorn() {
  const raw = new DatabaseSync(':memory:');
  raw.exec(readFileSync(new URL('../schema.sql', import.meta.url), 'utf8'));
  raw.prepare("INSERT INTO config VALUES ('pin_sal','s'), ('pin_hash', ?)").run(await hashPin('1234', 's'));
  raw.exec("INSERT INTO vies (num,nom,equipada,token) VALUES (1,'v1',1,'tok1')");
  return { DB: adaptaD1(raw), raw };
}
const peticio = (cos) => new Request('https://w.test/', { method: 'POST', body: JSON.stringify(cos), headers: { 'Content-Type': 'application/json' } });

test('una acció desconeguda o un mètode no POST es rebutgen', async () => {
  const env = await entorn();
  assert.equal((await gestiona(peticio({ action: 'no_existeix' }), env)).status, 400);
  assert.equal((await gestiona(new Request('https://w.test/'), env)).status, 405);
});
test('una acció de recepció sense PIN correcte no fa res', async () => {
  const env = await entorn();
  const r = await gestiona(peticio({ action: 'admin_participants', pin: 'malament' }), env);
  assert.equal((await r.json()).ok, false);
});
test('crear, cobrar i entrar amb el codi nou per HTTP', async () => {
  const env = await entorn();
  const crea = await (await gestiona(peticio({ action: 'admin_crear', pin: '1234', nom: 'Laia', cognoms: 'Prova', edat: 30, sexe: 'F', soci: 1 }), env, { dia: '2027-01-05' })).json();
  assert.equal(crea.ok, true);
  const cobra = await (await gestiona(peticio({ action: 'admin_cobrar', pin: '1234', codi: crea.codi, import: 15 }), env)).json();
  assert.equal(cobra.ok, true);
  const entra = await (await gestiona(peticio({ action: 'inici', codi: crea.codi }), env)).json();
  assert.equal(entra.ok, true);
});
test('marcar una via amb QR per HTTP i no duplicar-la', async () => {
  const env = await entorn();
  const crea = await (await gestiona(peticio({ action: 'admin_crear', pin: '1234', nom: 'Marc', cognoms: 'Prova', edat: 40, sexe: 'M', soci: 0 }), env, { dia: '2027-01-05' })).json();
  await gestiona(peticio({ action: 'admin_cobrar', pin: '1234', codi: crea.codi, import: 35 }), env);
  const a = await (await gestiona(peticio({ action: 'marcar', codi: crea.codi, via: 1, k: 'tok1' }), env)).json();
  const b = await (await gestiona(peticio({ action: 'marcar', codi: crea.codi, via: 1, k: 'tok1' }), env)).json();
  assert.equal(a.duplicada, false); assert.equal(b.duplicada, true);
});
test('els errors interns no mostren detall al client', async () => {
  const env = { DB: { prepare() { throw new Error('secret de la base'); } } };
  const r = await gestiona(peticio({ action: 'classificacio', codi: 'X' }), env);
  const t = await r.text();
  assert.equal(r.status, 500);
  assert.equal(t.includes('secret'), false);
});
