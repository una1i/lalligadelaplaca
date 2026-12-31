import { test } from 'node:test';
import assert from 'node:assert/strict';
import { categoriaAutomatica } from '../src/categories.js';

test('14 anys i menys: Sub 15 sense separar per sexe', () => {
  assert.equal(categoriaAutomatica(8, 'M'), 'SUB15');
  assert.equal(categoriaAutomatica(14, 'F'), 'SUB15');
});
test('15 a 49: absoluta separada per sexe', () => {
  assert.equal(categoriaAutomatica(15, 'M'), 'ABS_M');
  assert.equal(categoriaAutomatica(49, 'F'), 'ABS_F');
});
test('50 i més: màster 50 sense separar per sexe', () => {
  assert.equal(categoriaAutomatica(50, 'M'), 'MASTER50');
  assert.equal(categoriaAutomatica(70, 'F'), 'MASTER50');
});
test('dades no vàlides es rebutgen', () => {
  assert.throws(() => categoriaAutomatica(0, 'M'));
  assert.throws(() => categoriaAutomatica(30, 'X'));
  assert.throws(() => categoriaAutomatica(30.5, 'M'));
});
