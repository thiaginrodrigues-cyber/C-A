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

export function getLocationColor(code: string, index: number, family?: TransientFamily): string {
  if (family === 'SORTER') return '#22B8CF';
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
