// Categories definitives de la Lliga de la Placa 2027.
// Automàtiques per edat i sexe a la inscripció; recepció pot canviar-les.
// Club pxb no es calcula: l'assigna recepció a mà.
export const CATEGORIES = {
  SUB15: 'Sub 15',
  ABS_M: 'Absoluta masculina',
  ABS_F: 'Absoluta femenina',
  CLUB: 'Club pxb',
  MASTER50: 'Màster 50',
};

// edat: enter 1..120; sexe: 'M' | 'F'
export function categoriaAutomatica(edat, sexe) {
  if (!Number.isInteger(edat) || edat < 1 || edat > 120) throw new Error('edat no vàlida');
  if (sexe !== 'M' && sexe !== 'F') throw new Error('sexe no vàlid');
  if (edat <= 14) return 'SUB15';          // 14 i menys, sense separar per sexe
  if (edat >= 50) return 'MASTER50';       // 50 i més, sense separar per sexe
  return sexe === 'M' ? 'ABS_M' : 'ABS_F'; // 15 a 49, separat per sexe
}
