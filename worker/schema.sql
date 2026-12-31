-- Esquema D1 (esborrany). Sense dades personals ni secrets.
PRAGMA foreign_keys = ON;

CREATE TABLE config (
  clau TEXT PRIMARY KEY,
  valor TEXT NOT NULL
);

CREATE TABLE participants (
  codi TEXT PRIMARY KEY,
  nom TEXT NOT NULL,
  cognoms TEXT NOT NULL,
  edat INTEGER NOT NULL CHECK (edat BETWEEN 1 AND 120),
  sexe TEXT NOT NULL CHECK (sexe IN ('M','F')),
  soci INTEGER NOT NULL CHECK (soci IN (0,1)),
  categoria TEXT NOT NULL,
  tarifa REAL NOT NULL,
  disponibilitat TEXT,
  creat_el TEXT NOT NULL,
  pagat INTEGER NOT NULL DEFAULT 0 CHECK (pagat IN (0,1))
);
CREATE UNIQUE INDEX participants_nom ON participants (lower(nom), lower(cognoms));
CREATE INDEX participants_categoria ON participants (categoria);

CREATE TABLE vies (
  num INTEGER PRIMARY KEY CHECK (num BETWEEN 1 AND 99),
  nom TEXT,
  text TEXT,
  equipada INTEGER NOT NULL DEFAULT 0 CHECK (equipada IN (0,1)),
  token TEXT NOT NULL UNIQUE          -- clau del QR físic: no es regenera
);

-- una via per participant: la clau única evita registres dobles amb QR duplicats o peticions simultànies
CREATE TABLE encadenaments (
  participant TEXT NOT NULL REFERENCES participants(codi),
  via INTEGER NOT NULL REFERENCES vies(num),
  quan TEXT NOT NULL,
  PRIMARY KEY (participant, via)
);
CREATE INDEX encadenaments_via ON encadenaments (via);

CREATE TABLE pagaments (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  participant TEXT NOT NULL REFERENCES participants(codi),
  quan TEXT NOT NULL,
  concepte TEXT NOT NULL,
  import REAL NOT NULL,
  metode TEXT,
  tipus TEXT NOT NULL CHECK (tipus IN ('Cobrament','Rectificació')),
  observacions TEXT
);
CREATE INDEX pagaments_participant ON pagaments (participant);

CREATE TABLE samarretes (
  participant TEXT PRIMARY KEY REFERENCES participants(codi),
  talla TEXT NOT NULL,
  quantitat INTEGER NOT NULL DEFAULT 1 CHECK (quantitat >= 0),
  preu REAL NOT NULL,
  estat_pagament TEXT NOT NULL,
  estat_comanda TEXT NOT NULL,
  observacions TEXT
);
