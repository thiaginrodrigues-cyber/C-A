import type { TransientFamily } from '../types/warehouse';

const LOCATION_PALETTE = [
  '#22B8CF', // Cyan / Sky (PICSHORT01 style)
  '#F59E0B', // Amber / Orange (SUBIDA04 style)
  '#A78BFA', // Lavender / Violet (RUAA style)
  '#34D399', // Emerald (RUAD style)
  '#FB7185', // Coral Rose (RUAC style)
  '#38BDF8', // Light Blue (RUAG style)
  '#FBBF24', // Gold
  '#818CF8', // Indigo
  '#2DD4BF', // Teal
  '#F472B6', // Pink
];

const RECEBIMENTO_COLORS: Record<string, string> = {
  NUMEROS: '#22B8CF',
  AJUSTEREC: '#F59E0B',
  AJUSTESTR: '#E879F9',
  CQ: '#A78BFA',
  DEVO: '#FB7185',
  HIGHTIMEPICK: '#34D399',
  HIGHTIMEREIT: '#38BDF8',
  IMPAJUSTE: '#FBBF24',
  IMPORTED: '#818CF8',
  IMPPREARM: '#2DD4BF',
  MESAPROC: '#F472B6',
  PREARM: '#FB923C',
  STRC: '#4ADE80',
};

export function getLocationColor(code: string, index: number, family?: TransientFamily): string {
  const upperCode = code.trim().toUpperCase();
  if (upperCode === 'COLUNA C VAZIA') return '#22B8CF';
  if (upperCode === 'PICSHORT') return '#22B8CF';
  if (upperCode === 'SUBIDA') return '#F59E0B';
  if (upperCode === 'RUA') return '#A78BFA';
  if (RECEBIMENTO_COLORS[upperCode]) return RECEBIMENTO_COLORS[upperCode];
  // Prioritize matching iconic family tints for top items while ensuring distinct colors for multiple variations
  if (index === 0 && family === 'PICSHORT') return '#22B8CF';
  if (index === 1 && family === 'SUBIDA') return '#F59E0B';
  if (index < LOCATION_PALETTE.length) return LOCATION_PALETTE[index] ?? '#22B8CF';
  // Deterministic fallback hash
  let hash = 0;
  for (let i = 0; i < code.length; i++) {
    hash = code.charCodeAt(i) + ((hash << 5) - hash);
  }
  return LOCATION_PALETTE[Math.abs(hash) % LOCATION_PALETTE.length] ?? '#22B8CF';
}
