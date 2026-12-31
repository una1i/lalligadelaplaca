# Migració a Cloudflare Workers + D1 — estat actual

## Estat
Branca `migracio-cloudflare`. NO està desplegada. `main`, Netlify i l'Apps Script de producció no s'han tocat.

## Què està fet i provat (proves locals, 32 passen)
- Categories automàtiques per edat i sexe (Sub 15 ≤14; Absoluta 15–49 per sexe; Màster 50 ≥50; Club pxb assignat per recepció).
- Esquema D1 complet (`schema.sql`) amb claus i restriccions.
- Participant: inici, marcar via amb QR (sense duplicats), anular.
- Recepció al servidor (PIN amb hash): crear participant, cobrar, rectificar amb motiu, llistar.
- Classificació per categoria (només pagats; empat per hora).
- Samarretes: talla i entregada, un registre per participant; recompte per talla.
- Worker HTTP (`src/index.js`): accions POST amb `{action, ...}`.

## Què NO està fet (cal abans de comparar amb Netlify)
- Avisos, reptes, duels, comentaris, perfils, publicacions, reaccions, finals, podis, incidències, jutges, sessions.
- Exportació Excel d'inscripcions, pagaments i samarretes.
- Importació de les dades actuals (Google Sheets), validada i sense duplicats.
- Adaptació del frontend: l'app actual espera les respostes de l'Apps Script (camps com `vies`, `rank`, `avisos`); les respostes noves tenen un format diferent. Sense aquest canvi, les pantalles de classificació i inici no funcionaran.
- Proves de concurrència i rendiment contra D1 real.

## Passos per provar a Cloudflare (quan la base de prova existeixi)
1. Crea una base D1 de prova: `npx wrangler d1 create lliga-placa-prova`.
2. Posa el `database_id` a `wrangler.toml`.
3. Aplica l'esquema: `npx wrangler d1 execute lliga-placa-prova --file=schema.sql`.
4. Carrega el PIN de recepció com a hash (no en clar) a la taula `config`.
5. Desplega: `npx wrangler deploy` (només a la base de prova).

## Tornada enrere
Netlify i l'Apps Script actuals no es toquen. Per tornar enrere, simplement no apuntar el frontend a la URL del Worker.

## Compatibilitat
- Els QR físics porten `?via=N&k=TOKEN`. El token es guarda a `vies.token`, així que els QR existents seguirien valent si el token s'importa tal qual. Cal verificar-ho amb la importació.
- L'adreça de Netlify no canvia; només canvia l'API a la qual apunta el frontend.

## Límits del pla gratuït de Cloudflare
A revisar al tauler de Cloudflare abans de comparar (peticions diàries de Workers i lectures/escriptures de D1).
