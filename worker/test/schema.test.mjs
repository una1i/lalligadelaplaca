import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { DatabaseSync } from 'node:sqlite';

const raw = new DatabaseSync(':memory:');
raw.exec(readFileSync(new URL('../schema.sql', import.meta.url), 'utf8'));
raw.exec("INSERT INTO participants (codi,nom,cognoms,edat,sexe,soci,categoria,tarifa,creat_el) VALUES ('AB12','Laia','Prova',30,'F',1,'ABS_F',15,'x'), ('CD34','Marc','Prova',40,'M',0,'ABS_M',35,'x')");
raw.exec("INSERT INTO vies (num,nom,equipada,token) VALUES (1,'Via 1',1,'t1')");

test('l\'esquema complet es crea sense errors', () => {
  const taules = raw.prepare("SELECT name FROM sqlite_master WHERE type='table'").all().map(r => r.name);
  for (const t of ['config','participants','vies','encadenaments','pagaments','samarretes','lectures','avisos','reptes','duels','comentaris','perfils','publicacions','reaccions','sessions','problemes','jutges','finals','podis','ocults']) assert.ok(taules.includes(t), t);
});
test('una reacció per persona i publicació', () => {
  raw.exec("INSERT INTO publicacions (id,participant,quan,tipus) VALUES ('p1','AB12','x','foto')");
  raw.exec("INSERT INTO reaccions VALUES ('p1','AB12','👍')");
  assert.throws(() => raw.exec("INSERT INTO reaccions VALUES ('p1','AB12','🔥')"));
});
test('un duel no pot ser contra un mateix', () => {
  assert.throws(() => raw.exec("INSERT INTO duels (reptador,rival,estat,quan) VALUES ('AB12','AB12','pendent','x')"));
});
test('una posició de podi és única per categoria', () => {
  raw.exec("INSERT INTO podis (categoria,posicio,participant) VALUES ('ABS_F',1,'AB12')");
  assert.throws(() => raw.exec("INSERT INTO podis (categoria,posicio,participant) VALUES ('ABS_F',1,'CD34')"));
});
