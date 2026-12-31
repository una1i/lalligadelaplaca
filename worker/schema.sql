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

-- ---------- lectures de QR (abans fulla «Registres») ----------
CREATE TABLE lectures (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  quan TEXT NOT NULL,
  codi TEXT NOT NULL REFERENCES participants(codi),
  via INTEGER NOT NULL REFERENCES vies(num),
  correcta INTEGER NOT NULL DEFAULT 0 CHECK (correcta IN (0,1))
);
CREATE INDEX lectures_codi ON lectures (codi, via);

-- ---------- avisos i notificacions ----------
CREATE TABLE avisos (
  id TEXT PRIMARY KEY,
  quan TEXT NOT NULL,
  titol TEXT,
  text TEXT NOT NULL,
  fixat INTEGER NOT NULL DEFAULT 0 CHECK (fixat IN (0,1))
);
CREATE TABLE avisos_ocults (              -- avisos que un participant ha amagat
  participant TEXT NOT NULL REFERENCES participants(codi),
  avis TEXT NOT NULL REFERENCES avisos(id),
  PRIMARY KEY (participant, avis)
);

-- ---------- reptes i duels ----------
CREATE TABLE reptes (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  dia TEXT NOT NULL UNIQUE,
  via INTEGER NOT NULL REFERENCES vies(num),
  nom TEXT
);
CREATE TABLE duels (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  reptador TEXT NOT NULL REFERENCES participants(codi),
  rival TEXT NOT NULL REFERENCES participants(codi),
  estat TEXT NOT NULL CHECK (estat IN ('pendent','acceptat','rebutjat','acabat')),
  quan TEXT NOT NULL,
  CHECK (reptador <> rival)
);

-- ---------- comentaris de vies ----------
CREATE TABLE comentaris (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  via INTEGER NOT NULL REFERENCES vies(num),
  participant TEXT NOT NULL REFERENCES participants(codi),
  quan TEXT NOT NULL,
  text TEXT NOT NULL
);
CREATE INDEX comentaris_via ON comentaris (via);

-- ---------- perfils i publicacions (fotos a Cloudinary; aquí només la URL) ----------
CREATE TABLE perfils (
  participant TEXT PRIMARY KEY REFERENCES participants(codi),
  foto TEXT,
  instagram TEXT
);
CREATE TABLE publicacions (
  id TEXT PRIMARY KEY,
  via INTEGER REFERENCES vies(num),
  participant TEXT NOT NULL REFERENCES participants(codi),
  quan TEXT NOT NULL,
  tipus TEXT NOT NULL,
  url TEXT,
  text TEXT,
  esborrat INTEGER NOT NULL DEFAULT 0 CHECK (esborrat IN (0,1))
);
CREATE TABLE reaccions (
  publicacio TEXT NOT NULL REFERENCES publicacions(id),
  participant TEXT NOT NULL REFERENCES participants(codi),
  emoji TEXT NOT NULL,
  PRIMARY KEY (publicacio, participant)     -- una reacció per persona i publicació
);

-- ---------- sessions (token al dispositiu, només el hash) ----------
CREATE TABLE sessions (
  hash TEXT PRIMARY KEY,
  usuari TEXT,
  participant TEXT REFERENCES participants(codi),
  rol TEXT NOT NULL,
  creada TEXT NOT NULL,
  caduca TEXT NOT NULL
);

-- ---------- incidències i jutges ----------
CREATE TABLE problemes (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  quan TEXT NOT NULL,
  participant TEXT NOT NULL REFERENCES participants(codi),
  via INTEGER REFERENCES vies(num),
  text TEXT NOT NULL,
  llegit INTEGER NOT NULL DEFAULT 0 CHECK (llegit IN (0,1)),
  resolt INTEGER NOT NULL DEFAULT 0 CHECK (resolt IN (0,1))
);
CREATE TABLE jutges (
  usuari TEXT PRIMARY KEY,
  nom TEXT,
  codi_hash TEXT NOT NULL                   -- mai el codi en clar
);

-- ---------- finals i podis ----------
CREATE TABLE finals (
  categoria TEXT NOT NULL,
  posicio INTEGER NOT NULL CHECK (posicio >= 1),
  participant TEXT NOT NULL REFERENCES participants(codi),
  punts REAL,
  publicada INTEGER NOT NULL DEFAULT 0 CHECK (publicada IN (0,1)),
  PRIMARY KEY (categoria, posicio)
);
CREATE TABLE podis (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  categoria TEXT NOT NULL,
  posicio INTEGER NOT NULL CHECK (posicio BETWEEN 1 AND 3),
  participant TEXT NOT NULL REFERENCES participants(codi),
  UNIQUE (categoria, posicio)
);

-- ---------- configuració d'anys anteriors per a la classificació ----------
CREATE TABLE ocults (
  participant TEXT NOT NULL REFERENCES participants(codi),
  clau TEXT NOT NULL,
  PRIMARY KEY (participant, clau)
);
