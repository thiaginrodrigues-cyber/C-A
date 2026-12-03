export type TimeAlertTier =
  | 'decision_48h'
  | 'critical_7d'
  | 'adjustable_over_7d'
  | 'undated';

export type ActiveTimeAlertTier = 'decision_48h' | 'critical_7d' | 'adjustable_over_7d';

export interface TimeAlertTierMeta {
  tier: TimeAlertTier | 'ok';
  title: string;
  tag: string;
  shortLabel: string;
  badgeLabel: string;
  textClass: string;
  borderClass: string;
  activeBorderClass: string;
  bgClass: string;
}

export const TIME_ALERT_TIER_META: Record<TimeAlertTier | 'ok', TimeAlertTierMeta> = {
  decision_48h: {
    tier: 'decision_48h',
    title: 'ATÉ 48H',
    tag: 'ALERTA PADRÃO',
    shortLabel: 'Alerta padrão (≤ 48h)',
    badgeLabel: 'ATÉ 48H · ALERTA PADRÃO',
    textClass: 'text-amber-300',
    borderClass: 'border-amber-500/25 hover:border-amber-400/50',
    activeBorderClass: 'border-amber-400/75 bg-amber-500/[0.08]',
    bgClass: 'bg-[#101217]/60',
  },
  critical_7d: {
    tier: 'critical_7d',
    title: 'ATÉ 1 SEMANA',
    tag: 'ALERTA MÉDIO',
    shortLabel: 'Alerta médio (48h–1 sem)',
    badgeLabel: 'ATÉ 1 SEMANA · ALERTA MÉDIO',
    textClass: 'text-orange-300',
    borderClass: 'border-orange-500/25 hover:border-orange-400/50',
    activeBorderClass: 'border-orange-400/75 bg-orange-500/[0.08]',
    bgClass: 'bg-[#101217]/60',
  },
  adjustable_over_7d: {
    tier: 'adjustable_over_7d',
    title: 'ACIMA DE 1 SEMANA',
    tag: 'PASSIVO DE AJUSTE',
    shortLabel: 'Passivo de ajuste (> 1 sem)',
    badgeLabel: 'ACIMA DE 1 SEMANA · PASSIVO DE AJUSTE',
    textClass: 'text-red-300',
    borderClass: 'border-red-500/30 hover:border-red-400/55',
    activeBorderClass: 'border-red-400/80 bg-red-500/[0.12]',
    bgClass: 'bg-red-500/[0.06]',
  },
  undated: {
    tier: 'undated',
    title: 'SEM DATA',
    tag: 'SEM DATA',
    shortLabel: 'Sem data',
    badgeLabel: 'SEM DATA',
    textClass: 'text-slate-300',
    borderClass: 'border-white/15',
    activeBorderClass: 'border-white/35 bg-white/[0.07]',
    bgClass: 'bg-white/[0.04]',
  },
  ok: {
    tier: 'ok',
    title: 'ZERADO',
    tag: 'SEM DIVERGÊNCIA',
    shortLabel: 'Zerado',
    badgeLabel: 'SEM DIVERGÊNCIA',
    textClass: 'text-emerald-300',
    borderClass: 'border-emerald-500/30',
    activeBorderClass: 'border-emerald-400/70 bg-emerald-500/10',
    bgClass: 'bg-emerald-500/10',
  },
};

export const ACTIVE_TIME_ALERT_ORDER: readonly ActiveTimeAlertTier[] = [
  'decision_48h',
  'critical_7d',
  'adjustable_over_7d',
] as const;

export function classifyCalendarDateTier(
  dateKey: string,
  isCalendarDate: boolean,
  referenceMs = Date.now()
): TimeAlertTier {
  if (!isCalendarDate) return 'undated';
  const match = dateKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return 'undated';

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const rowDayStart = new Date(year, month - 1, day).getTime();
  if (!Number.isFinite(rowDayStart)) return 'undated';

  const refDate = new Date(referenceMs);
  const refDayStart = new Date(
    refDate.getFullYear(),
    refDate.getMonth(),
    refDate.getDate()
  ).getTime();

  const diffDays = Math.max(0, Math.round((refDayStart - rowDayStart) / 86400000));
  if (diffDays <= 2) return 'decision_48h';
  if (diffDays <= 7) return 'critical_7d';
  return 'adjustable_over_7d';
}
