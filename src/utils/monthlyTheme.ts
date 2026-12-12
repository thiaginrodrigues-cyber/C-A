export interface MonthlyVisualTheme {
  monthNumber: number; // 1..12
  monthLabel: string;
  campaignTag: string;
  lockupTop: string;
  lockupBottom: string;
  showCaSeal: boolean;
  accentHex: string;
  accentSoftHex: string;
  secondaryHex: string;
  beamColor1: string;
  beamColor2: string;
  beamColor3?: string;
  beamColor4?: string;
  pillBorderClass: string;
  pillBgClass: string;
  pillTextClass: string;
  campaignBadgeClass: string;
  radialBackground: string;
  seasonalIcon: 'ribbon_bf' | 'christmas' | 'sparkle';
}

const MONTH_LABELS: Record<number, string> = {
  1: 'JANEIRO',
  2: 'FEVEREIRO',
  3: 'MARÇO',
  4: 'ABRIL',
  5: 'MAIO',
  6: 'JUNHO',
  7: 'JULHO',
  8: 'AGOSTO',
  9: 'SETEMBRO',
  10: 'OUTUBRO',
  11: 'NOVEMBRO',
  12: 'DEZEMBRO',
};

/**
 * Tema executivo unificado da Plataforma Operacional JOEL:
 * Obsidiana profunda (#050709 / #0B0E14) + Ouro Champanhe (#DFC48F) + Ciano Luminoso (#56D0E8).
 * Mantém o selo C&A intacto e remove campanhas sazonais (como Feliz Natal).
 */
export function getRealWorldMonthlyTheme(date = new Date()): MonthlyVisualTheme {
  const monthNumber = date.getMonth() + 1;
  const monthLabel = MONTH_LABELS[monthNumber] ?? 'OPERAÇÃO';

  return {
    monthNumber,
    monthLabel,
    campaignTag: 'PLATAFORMA OPERACIONAL',
    lockupTop: 'PLATAFORMA',
    lockupBottom: 'OPERACIONAL',
    showCaSeal: true,
    accentHex: '#D8B878',
    accentSoftHex: '#8BE2EE',
    secondaryHex: '#56D0E8',
    beamColor1: 'rgba(223, 196, 143, 0.52)',
    beamColor2: 'rgba(86, 208, 232, 0.48)',
    beamColor3: 'rgba(227, 184, 104, 0.48)',
    beamColor4: 'rgba(152, 226, 236, 0.46)',
    pillBorderClass: 'border-[#DFC48F]/30',
    pillBgClass: 'bg-[#0B0E14]/85',
    pillTextClass: 'text-[#DFC48F]',
    campaignBadgeClass:
      'bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] text-[#11151C] border border-white/35 shadow-[0_0_20px_rgba(227,184,104,0.2),0_0_24px_rgba(125,224,238,0.16)]',
    radialBackground: [
      'radial-gradient(ellipse 56% 32% at 20% 0%, rgba(86, 208, 232, 0.09), transparent 70%)',
      'radial-gradient(ellipse 54% 30% at 84% 4%, rgba(223, 196, 143, 0.09), transparent 72%)',
      'radial-gradient(circle 54vmax at 50% 24%, #10141C 0%, #090C11 46%, #050709 84%)',
      'repeating-radial-gradient(circle at 50% 34%, rgba(255, 255, 255, 0.011) 0px, rgba(255, 255, 255, 0.011) 1px, transparent 1px, transparent 18px)',
    ].join(', '),
    seasonalIcon: 'sparkle',
  };
}
