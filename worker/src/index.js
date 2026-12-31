// Worker HTTP: una sola entrada POST amb {action, ...} (com l'API actual).
// Les accions de recepció es protegen dins de cada funció amb el PIN del servidor.
import { inici, marcar, anular } from './participant.js';
import { crearParticipant, cobrar, rectificar, llista } from './recepcio.js';
import { classificacio } from './classificacio.js';
import { guardaTalla, resumProveidor } from './samarretes.js';

const json = (obj, status = 200) => new Response(JSON.stringify(obj), {
  status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
});

// Ruta → funció. `ctx` porta la base de dades, el dia i el moment de la petició.
const ACCIONS = {
  inici: (ctx, b) => inici(ctx.db, String(b.codi || '').toUpperCase()),
  marcar: (ctx, b) => marcar(ctx.db, String(b.codi || '').toUpperCase(), Number(b.via), String(b.k || ''), ctx.ara),
  anular: (ctx, b) => anular(ctx.db, String(b.codi || '').toUpperCase(), Number(b.via)),
  classificacio: (ctx, b) => classificacio(ctx.db, String(b.codi || '').toUpperCase()),
  admin_crear: (ctx, b) => crearParticipant(ctx.db, b.pin, b, ctx.dia),
  admin_cobrar: (ctx, b) => cobrar(ctx.db, b.pin, String(b.codi || '').toUpperCase(), Number(b.import), String(b.metode || ''), ctx.ara),
  admin_rectificar: (ctx, b) => rectificar(ctx.db, b.pin, String(b.codi || '').toUpperCase(), Number(b.import), b.motiu, ctx.ara),
  admin_participants: (ctx, b) => llista(ctx.db, b.pin),
  admin_talla_guardar: (ctx, b) => guardaTalla(ctx.db, b.pin, String(b.codi || '').toUpperCase(), b.talla, !!b.entregada),
  admin_talles_resum: (ctx, b) => resumProveidor(ctx.db, b.pin),
};

export async function gestiona(request, env, opcions = {}) {
  if (request.method !== 'POST') return json({ ok: false, error: 'Mètode no permès' }, 405);
  let body;
  try { body = await request.json(); } catch (e) { return json({ ok: false, error: 'JSON no vàlid' }, 400); }
  const fn = ACCIONS[body && body.action];
  if (!fn) return json({ ok: false, error: 'Acció desconeguda' }, 400);
  const ara = new Date().toISOString();
  const ctx = { db: env.DB, ara, dia: ara.slice(0, 10), ...opcions };
  try {
    return json(await fn(ctx, body));
  } catch (e) {
    return json({ ok: false, error: 'Error intern' }, 500);   // no es retorna el detall de l'error
  }
}

export default { fetch: (request, env) => gestiona(request, env) };
