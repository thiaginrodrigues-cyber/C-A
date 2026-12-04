import React, { useEffect, useId, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  ChevronRight,
  Clock,
  Download,
  Layers,
  Maximize2,
  Minimize2,
  Search,
  Settings2,
  ShieldAlert,
  SlidersHorizontal,
  Table2,
  X,
} from 'lucide-react';
import type {
  SheetColumnInfo,
  SorterAlertTier,
  SorterCriteriaConfig,
  SorterReferenceMode,
  SorterSavedSnapshot,
} from '../types/warehouse';
import { exportRowsToXlsx, formatPtBrNumber } from '../utils/excelParser';
import { formatIsoDatePtBr } from '../utils/snapshotStorage';
import {
  extractSorterAnalytics,
  type SorterSetorSummary,
  type SorterSubgroupSummary,
} from '../utils/sorterEngine';
import { TIME_ALERT_TIER_META } from '../utils/timeAlertTiers';
import { SorterHistoryView } from './SorterHistoryView';

export type SorterSubTab = 'overview' | 'detailed' | 'history';

interface SorterDashboardProps {
  snapshots: SorterSavedSnapshot[];
  activeSnapshot: SorterSavedSnapshot;
  columns: SheetColumnInfo[];
  activeSubTab: SorterSubTab;
  selectedDateKeys: string[];
  selectedSorter: string;
  historySnapshots?: SorterSavedSnapshot[];
  onSelectSorter: (sorter: string) => void;
  onSwitchSubTab?: (tab: SorterSubTab) => void;
  onRequestUpload?: () => void;
  readOnly?: boolean;
  onSelectSnapshot?: (snapshotId: string) => void;
  onUpdateCriteria?: (next: SorterCriteriaConfig) => void;
  accentHex?: string;
  accentSoftHex?: string;
}

type TierFilter = 'ALL' | SorterAlertTier;

function formatSignedNumber(val: number): string {
  const hasDecimals = Math.abs(val % 1) > 0.001;
  const formatted = formatPtBrNumber(Math.abs(val), hasDecimals ? 2 : 0);
  if (val > 0.0001) return `+${formatted}`;
  if (val < -0.0001) return `−${formatted}`;
  return '0';
}

function formatQty(val: number): string {
  const hasDecimals = Math.abs(val % 1) > 0.001;
  return formatPtBrNumber(val, hasDecimals ? 2 : 0);
}

function formatBrl(val: number): string {
  const abs = Math.abs(val);
  const formatted = formatPtBrNumber(abs, 2);
  if (val < -0.0001) return `−R$ ${formatted}`;
  return `R$ ${formatted}`;
}

function formatRefClockPtBr(ms: number): string {
  const d = new Date(ms);
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const yyyy = d.getFullYear();
  const hh = String(d.getHours()).padStart(2, '0');
  const min = String(d.getMinutes()).padStart(2, '0');
  return `${dd}/${mm}/${yyyy} ${hh}:${min}`;
}

function cleanHeaderTitle(rawHeader: string, fallback: string): string {
  const trimmed = (rawHeader || '').trim();
  if (!trimmed || /^Coluna\s+/i.test(trimmed)) return fallback;
  return trimmed.toUpperCase();
}

function getTierMeta(tier: SorterAlertTier | 'ok') {
  const base = TIME_ALERT_TIER_META[tier];
  const Icon =
    tier === 'adjustable_over_7d'
      ? ShieldAlert
      : tier === 'critical_7d'
        ? AlertTriangle
        : tier === 'ok'
          ? CheckCircle2
          : Clock;
  return { ...base, Icon };
}

export const SorterDashboard: React.FC<SorterDashboardProps> = ({
  snapshots,
  activeSnapshot,
  columns,
  activeSubTab,
  selectedDateKeys,
  selectedSorter,
  historySnapshots,
  onSelectSorter,
  onSwitchSubTab,
  onRequestUpload,
  readOnly = false,
  onSelectSnapshot,
  onUpdateCriteria,
  accentHex = '#3B82F6',
  accentSoftHex = '#60A5FA',
}) => {
  const uid = useId();
  const [selectedTier, setSelectedTier] = useState<TierFilter>('ALL');
  const [hoveredGroup, setHoveredGroup] = useState<string | null>(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [isDetailModalOpen, setIsDetailModalOpen] = useState(false);
  const [expandedDetail, setExpandedDetail] = useState(false);
  const [showAllSetores, setShowAllSetores] = useState(false);
  const [showColumnConfig, setShowColumnConfig] = useState(false);

  const filterContextKey = `${activeSnapshot.id}::${selectedSorter}::${selectedDateKeys.join(',')}`;
  const [scopedFilters, setScopedFilters] = useState<{
    contextKey: string;
    setor: string;
    estilo: string;
    page: number;
  }>({ contextKey: filterContextKey, setor: 'ALL', estilo: 'ALL', page: 1 });

  const selectedSetor =
    scopedFilters.contextKey === filterContextKey ? scopedFilters.setor : 'ALL';
  const selectedEstilo =
    scopedFilters.contextKey === filterContextKey ? scopedFilters.estilo : 'ALL';
  const page = scopedFilters.contextKey === filterContextKey ? scopedFilters.page : 1;

  const setSelectedSetor = (action: React.SetStateAction<string>) => {
    setScopedFilters((prev) => {
      const base =
        prev.contextKey === filterContextKey
          ? prev
          : { contextKey: filterContextKey, setor: 'ALL', estilo: 'ALL', page: 1 };
      const nextVal = typeof action === 'function' ? action(base.setor) : action;
      return { ...base, setor: nextVal };
    });
  };

  const setSelectedEstilo = (action: React.SetStateAction<string>) => {
    setScopedFilters((prev) => {
      const base =
        prev.contextKey === filterContextKey
          ? prev
          : { contextKey: filterContextKey, setor: 'ALL', estilo: 'ALL', page: 1 };
      const nextVal = typeof action === 'function' ? action(base.estilo) : action;
      return { ...base, estilo: nextVal };
    });
  };

  const setPage = (action: React.SetStateAction<number>) => {
    setScopedFilters((prev) => {
      const base =
        prev.contextKey === filterContextKey
          ? prev
          : { contextKey: filterContextKey, setor: 'ALL', estilo: 'ALL', page: 1 };
      const nextVal = typeof action === 'function' ? action(base.page) : action;
      return { ...base, page: nextVal };
    });
  };

  useEffect(() => {
    if (!isDetailModalOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsDetailModalOpen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isDetailModalOpen]);

  const analytics = useMemo(
    () =>
      extractSorterAnalytics(activeSnapshot, {
        selectedDateKeys,
        selectedSorter,
      }),
    [activeSnapshot, selectedDateKeys, selectedSorter]
  );

  const labelC = useMemo(
    () => cleanHeaderTitle(analytics.headers.c, 'GRUPO'),
    [analytics.headers.c]
  );
  const labelD = useMemo(
    () => cleanHeaderTitle(analytics.headers.dCol, 'SUBGRUPO'),
    [analytics.headers.dCol]
  );
  const labelE = useMemo(
    () => cleanHeaderTitle(analytics.headers.e, 'PREÇO UNIT.'),
    [analytics.headers.e]
  );
  const labelF = useMemo(
    () => cleanHeaderTitle(analytics.headers.f, 'ON HAND_PACKING'),
    [analytics.headers.f]
  );
  const labelG = useMemo(
    () => cleanHeaderTitle(analytics.headers.g, 'ALLOCATED'),
    [analytics.headers.g]
  );
  const labelH = useMemo(() => {
    const h = (analytics.headers.h || '').trim();
    if (!h || /^Coluna\s+/i.test(h)) return 'SORTER';
    return h.toUpperCase();
  }, [analytics.headers.h]);

  const filteredGroups = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return analytics.bySetor.filter((g) => {
      if (selectedTier !== 'ALL') {
        const tierCount =
          selectedTier === 'decision_48h'
            ? g.decision48h.rowCount
            : selectedTier === 'critical_7d'
              ? g.critical7d.rowCount
              : selectedTier === 'adjustable_over_7d'
                ? g.adjustableOver7d.rowCount
                : g.undated.rowCount;
        if (tierCount === 0) return false;
      }
      if (q) {
        const groupMatch = g.setor.toLowerCase().includes(q);
        const subMatch = g.subgroups.some((s) => s.estilo.toLowerCase().includes(q));
        if (!groupMatch && !subMatch) return false;
      }
      return true;
    });
  }, [analytics.bySetor, selectedTier, searchTerm]);

  const activeGroupSummary: SorterSetorSummary | null = useMemo(() => {
    if (selectedSetor === 'ALL') return null;
    return analytics.bySetor.find((g) => g.setor === selectedSetor) || null;
  }, [analytics.bySetor, selectedSetor]);

  const activeGroupSubgroups: SorterSubgroupSummary[] = useMemo(() => {
    if (!activeGroupSummary) return [];
    const q = searchTerm.trim().toLowerCase();
    const groupMatchesDirectly = q
      ? activeGroupSummary.setor.toLowerCase().includes(q)
      : true;
    return activeGroupSummary.subgroups.filter((sub) => {
      if (selectedTier !== 'ALL') {
        const tierCount =
          selectedTier === 'decision_48h'
            ? sub.decision48h.rowCount
            : selectedTier === 'critical_7d'
              ? sub.critical7d.rowCount
              : selectedTier === 'adjustable_over_7d'
                ? sub.adjustableOver7d.rowCount
                : sub.undated.rowCount;
        if (tierCount === 0) return false;
      }
      if (q && !groupMatchesDirectly) {
        if (!sub.estilo.toLowerCase().includes(q)) return false;
      }
      return true;
    });
  }, [activeGroupSummary, selectedTier, searchTerm]);

  const availableEstilos = useMemo(() => {
    const set = new Set<string>();
    const sourceGroups =
      selectedSetor === 'ALL'
        ? analytics.bySetor
        : analytics.bySetor.filter((g) => g.setor === selectedSetor);
    for (const g of sourceGroups) {
      for (const s of g.subgroups) {
        set.add(s.estilo);
      }
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }));
  }, [analytics.bySetor, selectedSetor]);

  const filteredRows = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return analytics.rows.filter((r) => {
      if (selectedTier !== 'ALL' && r.tier !== selectedTier) return false;
      if (selectedSetor !== 'ALL' && r.setor !== selectedSetor) return false;
      if (selectedEstilo !== 'ALL' && r.estilo !== selectedEstilo) return false;
      if (q) {
        const hay = `${r.setor} ${r.estilo} ${r.sorter} ${r.rawSorter} ${r.dateLabel} ${r.ageLabel} ${r.rowNumber}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [analytics.rows, selectedTier, selectedSetor, selectedEstilo, searchTerm]);

  const filteredTotals = useMemo(() => {
    let f = 0;
    let g = 0;
    let totalValue = 0;
    for (const r of filteredRows) {
      f += r.colF;
      g += r.colG;
      totalValue += r.totalValue;
    }
    return { f, g, diff: f - g, totalValue };
  }, [filteredRows]);

  const pageSize = 50;
  const totalPages = Math.max(1, Math.ceil(filteredRows.length / pageSize));
  const safePage = Math.min(page, totalPages);
  const pagedRows = useMemo(() => {
    const start = (safePage - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, safePage]);

  const maxBarMagnitude = useMemo(() => {
    let m = 1;
    for (const s of analytics.bySorter) {
      m = Math.max(m, Math.abs(s.totalF), Math.abs(s.totalG), Math.abs(s.diff));
    }
    return m;
  }, [analytics.bySorter]);

  const handleExportExcel = () => {
    const summaryHeader: (string | number)[][] = [
      [
        labelH,
        labelF,
        labelG,
        'DIFERENÇA',
        'VALOR TOTAL (R$)',
        'ATÉ 48H (DECISÃO)',
        '48H A 1 SEMANA (CRÍTICO)',
        'ACIMA DE 1 SEMANA (AJUSTÁVEL)',
        'AJUSTÁVEL (R$)',
        'SEM DATA',
      ],
      [
        'GERAL',
        analytics.geral.totalF,
        analytics.geral.totalG,
        analytics.geral.diff,
        analytics.geral.totalValue,
        analytics.geral.decision48h.diff,
        analytics.geral.critical7d.diff,
        analytics.geral.adjustableOver7d.diff,
        analytics.geral.adjustableOver7d.totalValue,
        analytics.geral.undated.diff,
      ],
      ...analytics.bySorter.map((s) => [
        s.sorter,
        s.totalF,
        s.totalG,
        s.diff,
        s.totalValue,
        s.decision48h.diff,
        s.critical7d.diff,
        s.adjustableOver7d.diff,
        s.adjustableOver7d.totalValue,
        s.undated.diff,
      ]),
      [],
      [
        labelC,
        'DIFERENÇA',
        'VALOR TOTAL (R$)',
        'ATÉ 48H (R$)',
        '48H A 1 SEMANA (R$)',
        'AJUSTÁVEL > 1 SEM (R$)',
      ],
      ...analytics.bySetor.map((st) => [
        st.setor,
        st.diff,
        st.totalValue,
        st.decision48h.totalValue,
        st.critical7d.totalValue,
        st.adjustableOver7d.totalValue,
      ]),
      [],
      [
        labelC,
        labelD,
        labelE,
        'DIFERENÇA',
        'VALOR (R$)',
        'STATUS',
        labelH,
        'DATA',
        'PRAZO',
        labelF,
        labelG,
        'LINHA',
      ],
      ...filteredRows.map((r) => [
        r.setor,
        r.estilo,
        r.unitPrice,
        r.diff,
        r.totalValue,
        getTierMeta(r.tier).badgeLabel,
        r.sorter,
        r.dateLabel,
        r.ageLabel,
        r.colF,
        r.colG,
        r.rowNumber,
      ]),
    ];

    const dateTag = activeSnapshot.extractedDate || 'sorter';
    exportRowsToXlsx(`sorter_${dateTag}.xlsx`, 'Sorter', summaryHeader);
  };

  const canEditColumns =
    !readOnly && Boolean(onUpdateCriteria) && !activeSnapshot.isCloudCompact && columns.length > 0;

  if (activeSubTab === 'history') {
    return (
      <SorterHistoryView
        snapshots={historySnapshots && historySnapshots.length > 0 ? historySnapshots : snapshots}
        selectedSorter={selectedSorter}
        selectedDateKeys={selectedDateKeys}
        onRequestUpload={onRequestUpload}
        readOnly={readOnly}
        accentHex={accentHex}
        accentSoftHex={accentSoftHex}
      />
    );
  }

  if (activeSubTab === 'overview') {
    const deadlineCards = [
      {
        tier: 'decision_48h' as const,
        title: TIME_ALERT_TIER_META.decision_48h.title,
        tag: TIME_ALERT_TIER_META.decision_48h.tag,
        stats: analytics.geral.decision48h,
        border: TIME_ALERT_TIER_META.decision_48h.borderClass,
        bg: TIME_ALERT_TIER_META.decision_48h.bgClass,
        text: TIME_ALERT_TIER_META.decision_48h.textClass,
        Icon: Clock,
      },
      {
        tier: 'critical_7d' as const,
        title: TIME_ALERT_TIER_META.critical_7d.title,
        tag: TIME_ALERT_TIER_META.critical_7d.tag,
        stats: analytics.geral.critical7d,
        border: TIME_ALERT_TIER_META.critical_7d.borderClass,
        bg: TIME_ALERT_TIER_META.critical_7d.bgClass,
        text: TIME_ALERT_TIER_META.critical_7d.textClass,
        Icon: AlertTriangle,
      },
      {
        tier: 'adjustable_over_7d' as const,
        title: TIME_ALERT_TIER_META.adjustable_over_7d.title,
        tag: TIME_ALERT_TIER_META.adjustable_over_7d.tag,
        stats: analytics.geral.adjustableOver7d,
        border: TIME_ALERT_TIER_META.adjustable_over_7d.borderClass,
        bg: TIME_ALERT_TIER_META.adjustable_over_7d.bgClass,
        text: TIME_ALERT_TIER_META.adjustable_over_7d.textClass,
        Icon: ShieldAlert,
      },
    ];

    return (
      <div className="space-y-6">
        {/* Minimalist Unified Hero Card */}
        <div
          className="glow-card relative rounded-2xl border border-white/[0.08] bg-[#101217]/55 px-6 py-5 backdrop-blur-md"
          style={{ '--beam-delay': '0s', '--beam-speed': '7s' } as React.CSSProperties}
        >
          <div className="pointer-events-none absolute inset-0 overflow-hidden rounded-2xl">
            <div
              className="absolute inset-y-3 left-0 w-1 rounded-r-full"
              style={{ backgroundColor: accentHex }}
            />
          </div>

          <div className="mb-4 flex flex-wrap items-center justify-between gap-2 border-b border-white/[0.06] pb-2.5">
            <div className="flex items-center gap-2 font-mono text-[10px] tracking-wider text-slate-500">
              <span>{selectedSorter === 'ALL' ? 'SORTER · GERAL' : `SORTER · ${selectedSorter}`}</span>
              {selectedSorter !== 'ALL' && (
                <button
                  type="button"
                  onClick={() => onSelectSorter('ALL')}
                  className="inline-flex items-center gap-1 rounded-full border border-white/10 px-2 py-0.5 text-[9.5px] text-slate-300 hover:bg-white/10 hover:text-white"
                >
                  <X className="h-2.5 w-2.5" />
                  Todos
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {snapshots.length > 1 && onSelectSnapshot && (
                <select
                  id={`${uid}-detailed-snapshot`}
                  name="sorter-detailed-snapshot"
                  value={activeSnapshot.id}
                  onChange={(e) => onSelectSnapshot(e.target.value)}
                  aria-label="Selecionar arquivo do Sorter"
                  className="h-6 max-w-[220px] rounded-full border border-white/[0.08] bg-[#0B0D11]/80 px-2.5 font-mono text-[10px] text-slate-300 focus:border-blue-500 focus:outline-none"
                >
                  {snapshots.map((s) => (
                    <option key={s.id} value={s.id}>
                      {formatIsoDatePtBr(s.extractedDate)}
                    </option>
                  ))}
                </select>
              )}

              {onSwitchSubTab && (
                <>
                  <button
                    type="button"
                    onClick={() => onSwitchSubTab('history')}
                    className="inline-flex items-center gap-1 rounded-full px-2 py-0.5 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-white whitespace-nowrap shrink-0"
                  >
                    <span>Histórico</span>
                    <ArrowRight className="h-2.5 w-2.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedTier('ALL');
                      onSwitchSubTab('detailed');
                    }}
                    className="inline-flex items-center gap-1 rounded-full px-2 py-0.5 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-white whitespace-nowrap shrink-0"
                  >
                    <span>Visão Detalhada</span>
                    <ArrowRight className="h-2.5 w-2.5" />
                  </button>
                </>
              )}
            </div>
          </div>

          <div className="grid grid-cols-2 gap-5 pt-1 lg:grid-cols-4 lg:gap-0 lg:divide-x lg:divide-white/[0.07]">
            <div className="lg:pr-6" title={`${labelF} (Disponível)`}>
              <div
                className="truncate font-mono text-[10px] tracking-wider text-cyan-300"
                title={labelF}
              >
                {labelF}
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums sm:text-[28px]">
                {formatQty(analytics.geral.totalF)}
              </div>
            </div>

            <div className="lg:px-6" title={`${labelG} (Consumido)`}>
              <div
                className="truncate font-mono text-[10px] tracking-wider text-violet-300"
                title={labelG}
              >
                {labelG}
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums sm:text-[28px]">
                {formatQty(analytics.geral.totalG)}
              </div>
            </div>

            <div className="lg:px-6" title={`Saldo restante (${labelF} − ${labelG})`}>
              <div
                className="font-mono text-[10px] tracking-wider"
                style={{ color: accentSoftHex }}
              >
                DIFERENÇA
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums sm:text-[28px]">
                {formatSignedNumber(analytics.geral.diff)}
              </div>
            </div>

            <div className="lg:pl-6" title="Saldo restante acima de 1 semana">
              <div className="inline-flex items-center gap-1.5 font-mono text-[10px] tracking-wider text-red-300">
                <ShieldAlert className="h-3 w-3 shrink-0" />
                <span>PASSIVO DE AJUSTE</span>
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-red-200 tabular-nums sm:text-[28px]">
                {formatSignedNumber(analytics.geral.adjustableOver7d.diff)}
              </div>
            </div>
          </div>
        </div>

        {/* Minimalist Deadline Strip */}
        <section className="space-y-2.5">
          <div className="flex items-center justify-between px-1">
            <h2 className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-400">
              PRAZOS
            </h2>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
            {deadlineCards.map((card) => {
              const Icon = card.Icon;
              return (
                <button
                  key={card.tier}
                  type="button"
                  onClick={() => {
                    setSelectedTier(card.tier);
                    setPage(1);
                    onSwitchSubTab?.('detailed');
                  }}
                  className={`glow-card rounded-2xl border p-4 text-left backdrop-blur-md transition-colors ${card.border} ${card.bg}`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span
                      className={`inline-flex items-center gap-1.5 font-mono text-[10.5px] font-semibold tracking-wider ${card.text}`}
                    >
                      <Icon className="h-3.5 w-3.5 shrink-0" />
                      {card.title}
                    </span>
                    <span className={`font-mono text-[9.5px] tracking-wider ${card.text} opacity-85`}>
                      {card.tag}
                    </span>
                  </div>

                  <div className="mt-2.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums">
                    {formatSignedNumber(card.stats.diff)}
                  </div>

                  <div className="mt-2 flex items-center justify-between gap-2 border-t border-white/[0.06] pt-2 font-mono text-[10.5px] text-slate-400 tabular-nums">
                    <span className="truncate" title={labelF}>
                      {labelF}: <strong className="text-slate-200">{formatQty(card.stats.totalF)}</strong>
                    </span>
                    <span className="truncate" title={labelG}>
                      {labelG}: <strong className="text-slate-200">{formatQty(card.stats.totalG)}</strong>
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* Minimalist Per-Sorter Cards */}
        <section className="space-y-2.5">
          <div className="flex items-center justify-between px-1">
            <h2 className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-400">
              SORTERS
            </h2>
          </div>

          <div className="grid grid-cols-1 gap-4 lg:grid-cols-3">
            {analytics.bySorter.map((item) => {
              const meta = getTierMeta(item.highestAlertTier);
              const StatusIcon = meta.Icon;
              const isSelected = selectedSorter === item.sorter;

              return (
                <button
                  key={item.sorter}
                  type="button"
                  onClick={() => onSelectSorter(isSelected ? 'ALL' : item.sorter)}
                  className={`glow-card rounded-2xl border p-4 text-left backdrop-blur-md transition-colors ${
                    isSelected
                      ? 'border-white/40 bg-[#161B26]/85 ring-1 ring-white/25'
                      : 'border-white/[0.08] bg-[#101217]/60 hover:border-white/25 hover:bg-[#14171F]/80'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-mono text-sm font-bold tracking-tight text-white">
                      {item.sorter}
                    </span>
                    <span
                      className={`inline-flex items-center gap-1 font-mono text-[10px] font-medium ${meta.textClass}`}
                    >
                      <StatusIcon className="h-3 w-3 shrink-0" />
                      {meta.shortLabel}
                    </span>
                  </div>

                  <div className="mt-3 grid grid-cols-3 gap-2 border-y border-white/[0.06] py-2.5">
                    <div className="min-w-0">
                      <div
                        className="truncate font-mono text-[9.5px] text-slate-400"
                        title={labelF}
                      >
                        {labelF}
                      </div>
                      <div className="mt-0.5 font-mono text-sm font-bold text-cyan-300 tabular-nums">
                        {formatQty(item.totalF)}
                      </div>
                    </div>
                    <div className="min-w-0">
                      <div
                        className="truncate font-mono text-[9.5px] text-slate-400"
                        title={labelG}
                      >
                        {labelG}
                      </div>
                      <div className="mt-0.5 font-mono text-sm font-bold text-violet-300 tabular-nums">
                        {formatQty(item.totalG)}
                      </div>
                    </div>
                    <div className="min-w-0 text-right">
                      <div className="font-mono text-[9.5px] text-slate-400">DIFERENÇA</div>
                      <div className="mt-0.5 font-mono text-sm font-bold text-white tabular-nums">
                        {formatSignedNumber(item.diff)}
                      </div>
                    </div>
                  </div>

                  <div className="mt-2.5 space-y-1 font-mono text-[10.5px]">
                    <div className="flex items-center justify-between text-slate-300">
                      <span className="text-amber-300/90">≤ 48h</span>
                      <span className="tabular-nums">{formatSignedNumber(item.decision48h.diff)}</span>
                    </div>
                    <div className="flex items-center justify-between text-slate-300">
                      <span className="text-orange-300/90">48h – 1 sem</span>
                      <span className="tabular-nums">{formatSignedNumber(item.critical7d.diff)}</span>
                    </div>
                    <div className="flex items-center justify-between text-red-200">
                      <span className="font-semibold text-red-300">&gt; 1 sem</span>
                      <span className="font-bold tabular-nums">
                        {formatSignedNumber(item.adjustableOver7d.diff)}
                      </span>
                    </div>
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* Minimalist Comparative Bars */}
        <section className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-5 backdrop-blur-md">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] pb-3">
            <h3 className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-300">
              COMPARATIVO POR SORTER
            </h3>
            <div className="flex flex-wrap items-center gap-4 font-mono text-[10px] text-slate-400">
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2 w-2 rounded-xs bg-cyan-400" />
                <span className="max-w-[140px] truncate" title={labelF}>
                  {labelF}
                </span>
              </span>
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2 w-2 rounded-xs bg-violet-400" />
                <span className="max-w-[140px] truncate" title={labelG}>
                  {labelG}
                </span>
              </span>
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2 w-2 rounded-xs" style={{ backgroundColor: accentHex }} />
                <span>DIFERENÇA</span>
              </span>
            </div>
          </div>

          <div className="mt-4 space-y-3.5">
            {analytics.bySorter.map((s) => {
              const wF = Math.min(100, (Math.abs(s.totalF) / maxBarMagnitude) * 100);
              const wG = Math.min(100, (Math.abs(s.totalG) / maxBarMagnitude) * 100);
              const wD = Math.min(100, (Math.abs(s.diff) / maxBarMagnitude) * 100);
              return (
                <div key={s.sorter} className="space-y-1">
                  <div className="flex flex-wrap items-center justify-between gap-2 font-mono text-[11px]">
                    <span className="font-bold text-white">{s.sorter}</span>
                    <span className="text-slate-400 tabular-nums">
                      <span className="text-cyan-300">{formatQty(s.totalF)}</span>
                      {' · '}
                      <span className="text-violet-300">{formatQty(s.totalG)}</span>
                      {' · '}
                      <strong className="text-white">{formatSignedNumber(s.diff)}</strong>
                    </span>
                  </div>
                  <div className="space-y-1">
                    <div className="h-1.5 w-full overflow-hidden rounded-full bg-white/[0.05]">
                      <div
                        className="h-full rounded-full bg-cyan-400 transition-all"
                        style={{ width: `${Math.max(wF, s.totalF > 0 ? 1.5 : 0)}%` }}
                      />
                    </div>
                    <div className="h-1.5 w-full overflow-hidden rounded-full bg-white/[0.05]">
                      <div
                        className="h-full rounded-full bg-violet-400 transition-all"
                        style={{ width: `${Math.max(wG, s.totalG > 0 ? 1.5 : 0)}%` }}
                      />
                    </div>
                    <div className="h-1.5 w-full overflow-hidden rounded-full bg-white/[0.05]">
                      <div
                        className="h-full rounded-full transition-all"
                        style={{
                          width: `${Math.max(wD, Math.abs(s.diff) > 0 ? 1.5 : 0)}%`,
                          backgroundColor: accentHex,
                        }}
                      />
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </section>
      </div>
    );
  }

  // VISÃO DETALHADA (Grupo Col C -> Subgrupo Col D + Hover/Click Preview + Tela Flutuante Detalhe por Detalhe)
  const visibleGroups = showAllSetores
    ? filteredGroups
    : filteredGroups.slice(0, 8);

  const hasActiveDetailFilter =
    selectedTier !== 'ALL' ||
    selectedSetor !== 'ALL' ||
    selectedEstilo !== 'ALL' ||
    searchTerm.trim() !== '';

  const getGroupDisplayStats = (g: SorterSetorSummary) => {
    if (selectedTier === 'decision_48h') {
      return {
        diff: g.decision48h.diff,
        totalValue: g.decision48h.totalValue,
        rowCount: g.decision48h.rowCount,
      };
    }
    if (selectedTier === 'critical_7d') {
      return {
        diff: g.critical7d.diff,
        totalValue: g.critical7d.totalValue,
        rowCount: g.critical7d.rowCount,
      };
    }
    if (selectedTier === 'adjustable_over_7d') {
      return {
        diff: g.adjustableOver7d.diff,
        totalValue: g.adjustableOver7d.totalValue,
        rowCount: g.adjustableOver7d.rowCount,
      };
    }
    if (selectedTier === 'undated') {
      return {
        diff: g.undated.diff,
        totalValue: g.undated.totalValue,
        rowCount: g.undated.rowCount,
      };
    }
    return { diff: g.diff, totalValue: g.totalValue, rowCount: g.rowCount };
  };

  const openFloatingDetail = (group?: string, subgroup?: string) => {
    if (group !== undefined) setSelectedSetor(group);
    if (subgroup !== undefined) setSelectedEstilo(subgroup);
    setPage(1);
    setIsDetailModalOpen(true);
  };

  return (
    <div className="space-y-5 pb-16">
      {/* Minimalist Top Bar */}
      <div className="glow-card flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-white/[0.08] bg-[#101217]/60 px-5 py-3 backdrop-blur-md">
        <div className="flex flex-wrap items-center gap-3 min-w-0">
          {snapshots.length > 1 && onSelectSnapshot ? (
            <select
              id={`${uid}-overview-snapshot`}
              name="sorter-overview-snapshot"
              value={activeSnapshot.id}
              onChange={(e) => {
                setPage(1);
                setSelectedSetor('ALL');
                setSelectedEstilo('ALL');
                onSelectSnapshot(e.target.value);
              }}
              aria-label="Selecionar arquivo do Sorter"
              className="h-8 max-w-[260px] rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[11px] text-white focus:border-blue-500 focus:outline-none"
            >
              {snapshots.map((s) => (
                <option key={s.id} value={s.id}>
                  {formatIsoDatePtBr(s.extractedDate)}
                </option>
              ))}
            </select>
          ) : (
            <div className="min-w-0">
              <div className="truncate font-mono text-xs font-semibold text-white">
                {formatIsoDatePtBr(activeSnapshot.extractedDate)}
              </div>
            </div>
          )}

          <span className="inline-flex items-center gap-1.5 font-mono text-[10px] text-slate-400 tabular-nums">
            <Clock className="h-3 w-3 text-slate-500" />
            {formatRefClockPtBr(analytics.referenceMs)} ·{' '}
            {activeSnapshot.criteria.referenceMode === 'file_max'
              ? 'Última data do arquivo'
              : 'Tempo real'}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {!readOnly && onUpdateCriteria && (
            <button
              type="button"
              onClick={() => setShowColumnConfig((prev) => !prev)}
              className={`inline-flex h-8 items-center gap-1.5 rounded-full border px-3 font-mono text-[10px] font-semibold tracking-wider transition-colors whitespace-nowrap shrink-0 ${
                showColumnConfig
                  ? 'border-white/35 bg-white/15 text-white'
                  : 'border-white/15 bg-[#0B0D11]/85 text-slate-300 hover:border-white/30 hover:text-white'
              }`}
            >
              <Settings2 className="h-3 w-3" />
              CONFIGURAR
            </button>
          )}

          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex h-8 items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11] px-3.5 font-mono text-[10px] font-semibold tracking-wider text-white transition-colors hover:border-white/35 hover:bg-white/[0.08] whitespace-nowrap shrink-0"
          >
            <Download className="h-3 w-3" />
            EXPORTAR (.XLSX)
          </button>
        </div>
      </div>

      {/* Collapsible Column & Deadline Reference Config (Admin only) */}
      {showColumnConfig && !readOnly && onUpdateCriteria && (
        <div className="glow-card rounded-2xl border border-white/[0.12] bg-[#101217]/85 p-5 backdrop-blur-md">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] pb-3">
            <div className="flex items-center gap-2">
              <SlidersHorizontal className="h-4 w-4 text-slate-300" />
              <h3 className="text-xs font-bold tracking-wider text-white uppercase">
                Mapeamento e Prazo
              </h3>
            </div>
            <button
              type="button"
              onClick={() => setShowColumnConfig(false)}
              className="rounded-lg p-1 text-slate-400 hover:bg-white/10 hover:text-white"
              aria-label="Fechar configuração"
            >
              <X className="h-4 w-4" />
            </button>
          </div>

          <div className="mt-4 grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-5">
            {canEditColumns && (
              <>
                <label htmlFor={`${uid}-col-f`} className="block text-xs">
                  <span className="font-mono text-[10px] font-semibold text-slate-400">
                    VALOR 1 ({labelF})
                  </span>
                  <select
                    id={`${uid}-col-f`}
                    name="sorter-col-f"
                    value={activeSnapshot.criteria.colFLetter}
                    onChange={(e) =>
                      onUpdateCriteria({
                        ...activeSnapshot.criteria,
                        colFLetter: e.target.value,
                      })
                    }
                    className="mt-1.5 w-full rounded-lg border border-white/15 bg-[#0B0D11] px-3 py-2 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
                  >
                    {columns.map((c) => (
                      <option key={c.letter} value={c.letter}>
                        {c.letter} · {c.header || '(Sem título)'}
                      </option>
                    ))}
                  </select>
                </label>

                <label htmlFor={`${uid}-col-g`} className="block text-xs">
                  <span className="font-mono text-[10px] font-semibold text-slate-400">
                    VALOR 2 ({labelG})
                  </span>
                  <select
                    id={`${uid}-col-g`}
                    name="sorter-col-g"
                    value={activeSnapshot.criteria.colGLetter}
                    onChange={(e) =>
                      onUpdateCriteria({
                        ...activeSnapshot.criteria,
                        colGLetter: e.target.value,
                      })
                    }
                    className="mt-1.5 w-full rounded-lg border border-white/15 bg-[#0B0D11] px-3 py-2 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
                  >
                    {columns.map((c) => (
                      <option key={c.letter} value={c.letter}>
                        {c.letter} · {c.header || '(Sem título)'}
                      </option>
                    ))}
                  </select>
                </label>

                <label htmlFor={`${uid}-col-h`} className="block text-xs">
                  <span className="font-mono text-[10px] font-semibold text-slate-400">
                    {labelH}
                  </span>
                  <select
                    id={`${uid}-col-h`}
                    name="sorter-col-h"
                    value={activeSnapshot.criteria.colHLetter}
                    onChange={(e) =>
                      onUpdateCriteria({
                        ...activeSnapshot.criteria,
                        colHLetter: e.target.value,
                      })
                    }
                    className="mt-1.5 w-full rounded-lg border border-white/15 bg-[#0B0D11] px-3 py-2 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
                  >
                    {columns.map((c) => (
                      <option key={c.letter} value={c.letter}>
                        {c.letter} · {c.header || '(Sem título)'}
                      </option>
                    ))}
                  </select>
                </label>

                <label htmlFor={`${uid}-col-date`} className="block text-xs">
                  <span className="font-mono text-[10px] font-semibold text-slate-400">
                    DATA
                  </span>
                  <select
                    id={`${uid}-col-date`}
                    name="sorter-col-date"
                    value={activeSnapshot.criteria.dateColLetter}
                    onChange={(e) =>
                      onUpdateCriteria({
                        ...activeSnapshot.criteria,
                        dateColLetter: e.target.value,
                        manualDateCol: true,
                      })
                    }
                    className="mt-1.5 w-full rounded-lg border border-white/15 bg-[#0B0D11] px-3 py-2 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
                  >
                    <option value="">Sem coluna de data</option>
                    {columns.map((c) => (
                      <option key={c.letter} value={c.letter}>
                        {c.letter} · {c.header || '(Sem título)'}
                      </option>
                    ))}
                  </select>
                </label>
              </>
            )}

            <div className="space-y-2 text-xs">
              <label
                htmlFor={`${uid}-ref-mode`}
                className="block font-mono text-[10px] font-semibold text-slate-400"
              >
                REFERÊNCIA DO PRAZO
              </label>
              <select
                id={`${uid}-ref-mode`}
                name="sorter-ref-mode"
                value={activeSnapshot.criteria.referenceMode}
                onChange={(e) =>
                  onUpdateCriteria({
                    ...activeSnapshot.criteria,
                    referenceMode: e.target.value as SorterReferenceMode,
                  })
                }
                aria-label="Base de cálculo do prazo"
                className="w-full rounded-lg border border-white/15 bg-[#0B0D11] px-3 py-2 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                <option value="now">Agora (Tempo Real)</option>
                <option value="file_max">Última data do arquivo</option>
              </select>

              {canEditColumns && (
                <label
                  htmlFor={`${uid}-has-header`}
                  className="mt-2 inline-flex cursor-pointer items-center gap-2 text-[11px] text-slate-300"
                >
                  <input
                    id={`${uid}-has-header`}
                    name="sorter-has-header"
                    type="checkbox"
                    checked={activeSnapshot.criteria.hasHeaderRow}
                    onChange={(e) =>
                      onUpdateCriteria({
                        ...activeSnapshot.criteria,
                        hasHeaderRow: e.target.checked,
                      })
                    }
                    className="rounded border-white/20 bg-[#0B0D11]"
                  />
                  Linha 1 é cabeçalho
                </label>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Minimalist Valor & Prazos Hero Strip (Exact Same Col J Rules) */}
      <section className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/60 backdrop-blur-md">
        <div className="grid grid-cols-1 divide-y divide-white/[0.07] sm:grid-cols-2 lg:grid-cols-4 lg:divide-y-0 lg:divide-x">
          <button
            type="button"
            onClick={() => {
              setSelectedTier('ALL');
              setPage(1);
            }}
            className={`px-5 py-4 text-left transition-colors hover:bg-white/[0.03] ${
              selectedTier === 'ALL' ? 'bg-white/[0.03]' : ''
            }`}
          >
            <div className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-400 uppercase">
              VALOR DA DIFERENÇA
            </div>
            <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums">
              {formatBrl(analytics.geral.totalValue)}
            </div>
            <div className="mt-1 font-mono text-[11px] text-slate-400 tabular-nums">
              {formatSignedNumber(analytics.geral.diff)} pçs · Geral
            </div>
          </button>

          <button
            type="button"
            onClick={() => {
              setSelectedTier((prev) =>
                prev === 'adjustable_over_7d' ? 'ALL' : 'adjustable_over_7d'
              );
              setPage(1);
            }}
            className={`px-5 py-4 text-left transition-colors hover:bg-white/[0.03] ${
              selectedTier === 'adjustable_over_7d' ? 'bg-red-500/[0.07]' : ''
            }`}
          >
            <div className="flex items-center gap-1.5 font-mono text-[10.5px] font-semibold tracking-wider text-red-300 uppercase">
              <ShieldAlert className="h-3.5 w-3.5 shrink-0" />
              PASSIVO DE AJUSTE
            </div>
            <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-red-300 tabular-nums">
              {formatBrl(analytics.geral.adjustableOver7d.totalValue)}
            </div>
            <div className="mt-1 font-mono text-[11px] text-slate-400 tabular-nums">
              {formatSignedNumber(analytics.geral.adjustableOver7d.diff)} pçs · Acima de 1 sem
            </div>
          </button>

          <button
            type="button"
            onClick={() => {
              setSelectedTier((prev) =>
                prev === 'decision_48h' ? 'ALL' : 'decision_48h'
              );
              setPage(1);
            }}
            className={`px-5 py-4 text-left transition-colors hover:bg-white/[0.03] ${
              selectedTier === 'decision_48h' ? 'bg-amber-500/[0.07]' : ''
            }`}
          >
            <div className="flex items-center gap-1.5 font-mono text-[10.5px] font-semibold tracking-wider text-amber-300 uppercase">
              <Clock className="h-3.5 w-3.5 shrink-0" />
              ATÉ 48H · ALERTA PADRÃO
            </div>
            <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-amber-300 tabular-nums">
              {formatBrl(analytics.geral.decision48h.totalValue)}
            </div>
            <div className="mt-1 font-mono text-[11px] text-slate-400 tabular-nums">
              {formatSignedNumber(analytics.geral.decision48h.diff)} pçs
            </div>
          </button>

          <button
            type="button"
            onClick={() => {
              setSelectedTier((prev) =>
                prev === 'critical_7d' ? 'ALL' : 'critical_7d'
              );
              setPage(1);
            }}
            className={`px-5 py-4 text-left transition-colors hover:bg-white/[0.03] ${
              selectedTier === 'critical_7d' ? 'bg-orange-500/[0.07]' : ''
            }`}
          >
            <div className="flex items-center gap-1.5 font-mono text-[10.5px] font-semibold tracking-wider text-orange-300 uppercase">
              <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
              ATÉ 1 SEM · ALERTA MÉDIO
            </div>
            <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-orange-300 tabular-nums">
              {formatBrl(analytics.geral.critical7d.totalValue)}
            </div>
            <div className="mt-1 font-mono text-[11px] text-slate-400 tabular-nums">
              {formatSignedNumber(analytics.geral.critical7d.diff)} pçs
            </div>
          </button>
        </div>
      </section>

      {analytics.diagnostics.missingPriceCount > 0 && (
        <div className="flex items-center gap-2 rounded-xl border border-amber-500/25 bg-amber-500/[0.06] px-4 py-2 font-mono text-[11px] text-amber-200">
          <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-300" />
          <span className="tabular-nums">
            {formatPtBrNumber(analytics.diagnostics.missingPriceCount)} itens com diferença (
            {formatSignedNumber(analytics.diagnostics.missingPriceDiff)} pçs) estão com{' '}
            {labelE} zerado ou vazio na planilha.
          </span>
        </div>
      )}

      {/* Filter Toolbar for Grupos & Subgrupos */}
      <div className="flex flex-wrap items-center justify-between gap-3 px-1">
        <div className="flex flex-wrap items-center gap-2 flex-1">
          <div className="relative min-w-[210px] max-w-xs flex-1">
            <Search className="pointer-events-none absolute top-1/2 left-3 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              id={`${uid}-group-search`}
              name="sorter-group-search"
              aria-label="Buscar grupo ou subgrupo"
              type="text"
              value={searchTerm}
              onChange={(e) => {
                setSearchTerm(e.target.value);
                setPage(1);
              }}
              placeholder="Buscar grupo ou subgrupo..."
              className="h-8 w-full rounded-full border border-white/15 bg-[#0B0D11] pr-3 pl-8 text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
            />
          </div>

          <select
            id={`${uid}-tier-filter`}
            name="sorter-tier-filter"
            value={selectedTier}
            onChange={(e) => {
              setSelectedTier(e.target.value as TierFilter);
              setPage(1);
            }}
            aria-label="Filtrar grupos por prazo"
            className="h-8 rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[11px] text-white focus:border-blue-500 focus:outline-none"
          >
            <option value="ALL">Prazo: Todos</option>
            <option value="adjustable_over_7d">Acima de 1 Semana (Passivo de ajuste)</option>
            <option value="critical_7d">Até 1 Semana (Alerta médio)</option>
            <option value="decision_48h">Até 48h (Alerta padrão)</option>
            <option value="undated">Sem data</option>
          </select>

          {hasActiveDetailFilter && (
            <button
              type="button"
              onClick={() => {
                setSelectedTier('ALL');
                setSelectedSetor('ALL');
                setSelectedEstilo('ALL');
                setSearchTerm('');
                setPage(1);
              }}
              className="inline-flex h-8 items-center gap-1 rounded-full px-2.5 font-mono text-[10.5px] text-slate-400 hover:bg-white/10 hover:text-white whitespace-nowrap shrink-0"
            >
              <X className="h-3 w-3" />
              Limpar
            </button>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <span className="font-mono text-[10.5px] text-slate-400 tabular-nums">
            {formatPtBrNumber(filteredGroups.length)} grupos ({labelC})
          </span>

          {filteredGroups.length > 8 && (
            <button
              type="button"
              onClick={() => setShowAllSetores((prev) => !prev)}
              className="inline-flex h-8 items-center gap-1 rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[10.5px] text-slate-300 transition-colors hover:border-white/30 hover:text-white whitespace-nowrap shrink-0"
            >
              {showAllSetores
                ? 'Mostrar top 8'
                : `+ Ver todos (${filteredGroups.length})`}
            </button>
          )}
        </div>
      </div>

      {/* Grupos Grid (Coluna C) with Hover Preview & Click Subgrupo Breakdown */}
      {visibleGroups.length === 0 ? (
        <div className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/60 px-5 py-8 text-center text-xs text-slate-400">
          Nenhum grupo encontrado para os filtros selecionados.
        </div>
      ) : (
        <section className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4 overflow-visible">
          {visibleGroups.map((grp) => {
            const isSelected = selectedSetor === grp.setor;
            const isHovered = hoveredGroup === grp.setor;
            const meta = getTierMeta(grp.highestAlertTier);
            const StatusIcon = meta.Icon;
            const stats = getGroupDisplayStats(grp);
            const topHoverSubgroups = grp.subgroups.slice(0, 5);

            return (
              <div
                key={grp.setor}
                className="relative"
                onMouseEnter={() => setHoveredGroup(grp.setor)}
                onMouseLeave={() =>
                  setHoveredGroup((prev) => (prev === grp.setor ? null : prev))
                }
              >
                <button
                  type="button"
                  onClick={() => {
                    setSelectedSetor((prev) => (prev === grp.setor ? 'ALL' : grp.setor));
                    setSelectedEstilo('ALL');
                    setPage(1);
                  }}
                  className={`glow-card w-full rounded-xl border px-4 py-3.5 text-left transition-colors ${
                    isSelected
                      ? 'border-white/40 bg-white/[0.07]'
                      : 'border-white/[0.08] bg-[#101217]/60 hover:border-white/25 hover:bg-white/[0.04]'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="truncate font-mono text-xs font-bold text-white">
                      {grp.setor}
                    </span>
                    <span
                      className={`inline-flex items-center gap-1 font-mono text-[10px] font-medium whitespace-nowrap shrink-0 ${meta.textClass}`}
                    >
                      <StatusIcon className="h-3 w-3 shrink-0" />
                      {meta.shortLabel}
                    </span>
                  </div>

                  <div className="mt-2 font-mono text-xl font-bold tracking-tight text-white tabular-nums">
                    {formatBrl(stats.totalValue)}
                  </div>

                  <div className="mt-1.5 flex items-center justify-between gap-2 font-mono text-[10.5px] text-slate-400 tabular-nums">
                    <span>
                      {formatSignedNumber(stats.diff)} pçs · {grp.subgroups.length} subgrupos
                    </span>
                    <span className="text-red-300/90">
                      Ajuste: {formatBrl(grp.adjustableOver7d.totalValue)}
                    </span>
                  </div>
                </button>

                {/* Hover Floating Subgrupo Preview */}
                {isHovered && !isSelected && topHoverSubgroups.length > 0 && (
                  <div className="pointer-events-none absolute top-[calc(100%+6px)] right-0 left-0 z-30 rounded-xl border border-white/20 bg-[#0B0D11]/95 p-3 shadow-2xl backdrop-blur-md">
                    <div className="flex items-center justify-between border-b border-white/[0.08] pb-1.5 font-mono text-[10px] tracking-wider text-slate-400 uppercase">
                      <span>SUBGRUPOS · {grp.setor}</span>
                      <span>{grp.subgroups.length} itens</span>
                    </div>
                    <div className="mt-2 space-y-1.5">
                      {topHoverSubgroups.map((sub) => (
                        <div
                          key={sub.estilo}
                          className="flex items-center justify-between gap-2 text-[11px]"
                        >
                          <span className="truncate text-slate-200">{sub.estilo}</span>
                          <span className="font-mono font-semibold text-white tabular-nums whitespace-nowrap shrink-0">
                            {formatSignedNumber(sub.diff)} pçs · {formatBrl(sub.totalValue)}
                          </span>
                        </div>
                      ))}
                    </div>
                    {grp.subgroups.length > 5 && (
                      <div className="mt-2 border-t border-white/[0.07] pt-1.5 font-mono text-[10px] text-slate-400">
                        +{grp.subgroups.length - 5} subgrupos
                      </div>
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </section>
      )}

      {/* Expanded Subgrupos Breakdown when a Grupo (Col C) is clicked */}
      {activeGroupSummary && (
        <section className="glow-card rounded-2xl border border-white/[0.12] bg-[#101217]/75 p-5 backdrop-blur-md">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] pb-4">
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <Layers className="h-4 w-4 text-slate-300 shrink-0" />
                <h3 className="font-mono text-sm font-bold text-white">
                  {activeGroupSummary.setor}
                </h3>
                <span className="font-mono text-[11px] text-slate-400 tabular-nums">
                  · {activeGroupSubgroups.length} subgrupos ({labelD}) ·{' '}
                  {formatSignedNumber(activeGroupSummary.diff)} pçs ·{' '}
                  {formatBrl(activeGroupSummary.totalValue)}
                </span>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => openFloatingDetail(activeGroupSummary.setor, 'ALL')}
                className="inline-flex h-8 items-center gap-1.5 rounded-full border border-white/20 bg-[#0B0D11] px-3.5 font-mono text-[10.5px] font-semibold text-white transition-colors hover:border-white/40 hover:bg-white/[0.08] whitespace-nowrap shrink-0"
              >
                <Table2 className="h-3.5 w-3.5" />
                Detalhe por detalhe ({formatPtBrNumber(activeGroupSummary.rowCount)})
              </button>

              <button
                type="button"
                onClick={() => {
                  setSelectedSetor('ALL');
                  setSelectedEstilo('ALL');
                }}
                className="inline-flex h-8 items-center gap-1 rounded-full px-2.5 font-mono text-[10.5px] text-slate-400 hover:bg-white/10 hover:text-white whitespace-nowrap shrink-0"
              >
                <X className="h-3.5 w-3.5" />
                Fechar grupo
              </button>
            </div>
          </div>

          <div className="mt-4 overflow-x-auto rounded-xl border border-white/[0.07]">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-white/[0.08] bg-[#0B0D11] font-mono text-[10px] tracking-wider text-slate-400">
                  <th className="px-3.5 py-2.5">{labelD} (SUBGRUPO)</th>
                  <th className="px-3.5 py-2.5 text-right">{labelE} MÉDIO</th>
                  <th className="px-3.5 py-2.5 text-right">DIFERENÇA</th>
                  <th className="px-3.5 py-2.5 text-right">VALOR</th>
                  <th className="px-3.5 py-2.5 text-right">ATÉ 48H</th>
                  <th className="px-3.5 py-2.5 text-right">48H – 1 SEM</th>
                  <th className="px-3.5 py-2.5 text-right">AJUSTÁVEL (&gt; 1 SEM)</th>
                  <th className="px-3.5 py-2.5">STATUS</th>
                  <th className="px-3.5 py-2.5 text-right">ITENS</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.05] bg-[#0E1117]/50">
                {activeGroupSubgroups.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="px-4 py-6 text-center text-xs text-slate-400">
                      Nenhum subgrupo encontrado neste filtro.
                    </td>
                  </tr>
                ) : (
                  activeGroupSubgroups.map((sub) => {
                    const meta = getTierMeta(sub.highestAlertTier);
                    const SubIcon = meta.Icon;
                    return (
                      <tr
                        key={sub.estilo}
                        onClick={() =>
                          openFloatingDetail(activeGroupSummary.setor, sub.estilo)
                        }
                        className="cursor-pointer transition-colors hover:bg-white/[0.05]"
                      >
                        <td className="px-3.5 py-2.5 font-mono text-xs font-semibold text-white">
                          {sub.estilo}
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-[11px] text-slate-300 tabular-nums whitespace-nowrap">
                          {formatBrl(sub.avgUnitPrice)}
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-xs font-semibold text-white tabular-nums whitespace-nowrap">
                          {formatSignedNumber(sub.diff)}
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-xs font-bold text-white tabular-nums whitespace-nowrap">
                          {formatBrl(sub.totalValue)}
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-[11px] text-amber-300 tabular-nums whitespace-nowrap">
                          {formatBrl(sub.decision48h.totalValue)}
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-[11px] text-orange-300 tabular-nums whitespace-nowrap">
                          {formatBrl(sub.critical7d.totalValue)}
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-[11px] font-semibold text-red-300 tabular-nums whitespace-nowrap">
                          {formatBrl(sub.adjustableOver7d.totalValue)}
                        </td>
                        <td className="px-3.5 py-2.5 whitespace-nowrap">
                          <span
                            className={`inline-flex items-center gap-1 font-mono text-[10.5px] font-medium ${meta.textClass}`}
                          >
                            <SubIcon className="h-3 w-3 shrink-0" />
                            {meta.shortLabel}
                          </span>
                        </td>
                        <td className="px-3.5 py-2.5 text-right font-mono text-[11px] text-slate-300 tabular-nums whitespace-nowrap">
                          <span className="inline-flex items-center gap-1">
                            {formatPtBrNumber(sub.rowCount)}
                            <ChevronRight className="h-3 w-3 text-slate-500" />
                          </span>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* Compact Launcher Strip (Replaces Giant Inline Table Square) */}
      <div className="glow-card flex flex-wrap items-center justify-between gap-3 rounded-xl border border-white/[0.08] bg-[#101217]/60 px-4 py-3 backdrop-blur-md">
        <div className="flex flex-wrap items-center gap-3 font-mono text-[11px] tabular-nums">
          <span className="font-semibold text-white">Detalhe por detalhe</span>
          <span className="text-slate-400">
            {formatPtBrNumber(filteredRows.length)} linhas
          </span>
          <span className="text-slate-300">
            <span className="text-slate-500">DIF:</span>{' '}
            <strong className="text-white">{formatSignedNumber(filteredTotals.diff)}</strong>
          </span>
          <span className="text-slate-300">
            <span className="text-slate-500">VALOR:</span>{' '}
            <strong className="text-white">{formatBrl(filteredTotals.totalValue)}</strong>
          </span>
        </div>

        <button
          type="button"
          onClick={() => openFloatingDetail()}
          className="inline-flex h-8 items-center gap-1.5 rounded-full border border-white/20 bg-[#0B0D11] px-3.5 font-mono text-[10.5px] font-semibold text-white transition-colors hover:border-white/40 hover:bg-white/[0.08] whitespace-nowrap shrink-0"
        >
          <Table2 className="h-3.5 w-3.5" />
          Abrir tela flutuante
        </button>
      </div>

      {/* Discreet Floating Option Button */}
      {!isDetailModalOpen && (
        <button
          type="button"
          onClick={() => openFloatingDetail()}
          className="fixed right-5 bottom-5 z-40 inline-flex h-10 items-center gap-2 rounded-full border border-white/25 bg-[#0B0D11]/95 px-4 font-mono text-[11px] font-semibold text-white shadow-2xl backdrop-blur-md transition-colors hover:border-white/45 hover:bg-[#141821] whitespace-nowrap"
        >
          <Table2 className="h-3.5 w-3.5 text-slate-300" />
          <span>Detalhe por detalhe</span>
          <span className="text-slate-400 tabular-nums">
            · {formatPtBrNumber(filteredRows.length)}
          </span>
        </button>
      )}

      {/* Floating Screen (Tela Flutuante) for Row-by-Row Inspection */}
      {isDetailModalOpen &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="fixed inset-0 z-[90] flex items-center justify-center bg-black/75 p-4 sm:p-6 backdrop-blur-sm"
            onClick={(e) => {
              if (e.target === e.currentTarget) setIsDetailModalOpen(false);
            }}
          >
            <div className="flex max-h-[88vh] w-full max-w-6xl flex-col overflow-hidden rounded-2xl border border-white/15 bg-[#0E1117] shadow-2xl">
            {/* Modal Header */}
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] px-5 py-4">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <Table2 className="h-4 w-4 text-slate-300 shrink-0" />
                  <h2 className="font-mono text-sm font-bold text-white">
                    Detalhe por detalhe
                  </h2>
                  <span className="font-mono text-[11px] text-slate-400">
                    {selectedSetor === 'ALL' ? 'Todos os grupos' : selectedSetor}
                    {selectedEstilo !== 'ALL' ? ` / ${selectedEstilo}` : ''}
                  </span>
                </div>
                <div className="mt-1 flex flex-wrap items-center gap-3 font-mono text-[11px] text-slate-400 tabular-nums">
                  <span>{formatPtBrNumber(filteredRows.length)} itens</span>
                  <span>
                    DIF:{' '}
                    <strong className="text-white">
                      {formatSignedNumber(filteredTotals.diff)}
                    </strong>
                  </span>
                  <span>
                    VALOR:{' '}
                    <strong className="text-white">
                      {formatBrl(filteredTotals.totalValue)}
                    </strong>
                  </span>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setExpandedDetail((prev) => !prev);
                    setPage(1);
                  }}
                  className={`inline-flex h-8 items-center gap-1.5 rounded-full border px-3 font-mono text-[10.5px] font-semibold transition-colors whitespace-nowrap shrink-0 ${
                    expandedDetail
                      ? 'border-white/35 bg-white/15 text-white'
                      : 'border-white/15 bg-[#0B0D11] text-slate-200 hover:border-white/35 hover:text-white'
                  }`}
                >
                  {expandedDetail ? (
                    <>
                      <Minimize2 className="h-3 w-3" />
                      Modo simples
                    </>
                  ) : (
                    <>
                      <Maximize2 className="h-3 w-3" />
                      + Colunas extras
                    </>
                  )}
                </button>

                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="inline-flex h-8 items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[10.5px] font-semibold text-white transition-colors hover:border-white/35 hover:bg-white/[0.08] whitespace-nowrap shrink-0"
                >
                  <Download className="h-3 w-3" />
                  Exportar
                </button>

                <button
                  type="button"
                  onClick={() => setIsDetailModalOpen(false)}
                  aria-label="Fechar tela flutuante"
                  className="inline-flex h-8 items-center gap-1 rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[10.5px] text-slate-200 hover:border-white/35 hover:text-white whitespace-nowrap shrink-0"
                >
                  <X className="h-3.5 w-3.5" />
                  Fechar
                </button>
              </div>
            </div>

            {/* Modal Filters */}
            <div className="flex flex-wrap items-center gap-2 border-b border-white/[0.07] bg-[#0B0D11]/60 px-5 py-3">
              <div className="relative min-w-[180px] max-w-xs flex-1">
                <Search className="pointer-events-none absolute top-1/2 left-3 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  id={`${uid}-modal-search`}
                  name="sorter-modal-search"
                  aria-label="Buscar grupo, subgrupo ou sorter"
                  type="text"
                  value={searchTerm}
                  onChange={(e) => {
                    setSearchTerm(e.target.value);
                    setPage(1);
                  }}
                  placeholder="Buscar grupo, subgrupo ou sorter..."
                  className="h-8 w-full rounded-full border border-white/15 bg-[#0B0D11] pr-3 pl-8 text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                />
              </div>

              {analytics.availableSetores.length > 0 && (
                <select
                  id={`${uid}-modal-setor`}
                  name="sorter-modal-setor"
                  value={selectedSetor}
                  onChange={(e) => {
                    setSelectedSetor(e.target.value);
                    setSelectedEstilo('ALL');
                    setPage(1);
                  }}
                  aria-label="Filtrar por grupo"
                  className="h-8 max-w-[180px] rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[11px] text-white focus:border-blue-500 focus:outline-none"
                >
                  <option value="ALL">Grupo: Todos</option>
                  {analytics.availableSetores.map((setor) => (
                    <option key={setor} value={setor}>
                      {setor}
                    </option>
                  ))}
                </select>
              )}

              {availableEstilos.length > 0 && (
                <select
                  id={`${uid}-modal-estilo`}
                  name="sorter-modal-estilo"
                  value={selectedEstilo}
                  onChange={(e) => {
                    setSelectedEstilo(e.target.value);
                    setPage(1);
                  }}
                  aria-label="Filtrar por subgrupo"
                  className="h-8 max-w-[200px] rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[11px] text-white focus:border-blue-500 focus:outline-none"
                >
                  <option value="ALL">Subgrupo: Todos</option>
                  {availableEstilos.map((estilo) => (
                    <option key={estilo} value={estilo}>
                      {estilo}
                    </option>
                  ))}
                </select>
              )}

              <select
                id={`${uid}-modal-tier`}
                name="sorter-modal-tier"
                value={selectedTier}
                onChange={(e) => {
                  setSelectedTier(e.target.value as TierFilter);
                  setPage(1);
                }}
                aria-label="Filtrar por prazo"
                className="h-8 rounded-full border border-white/15 bg-[#0B0D11] px-3 font-mono text-[11px] text-white focus:border-blue-500 focus:outline-none"
              >
                <option value="ALL">Prazo: Todos</option>
                <option value="adjustable_over_7d">Acima de 1 Semana (Ajustável)</option>
                <option value="critical_7d">48h – 1 Semana (Crítico)</option>
                <option value="decision_48h">Até 48h (Decisão)</option>
                <option value="undated">Sem data</option>
              </select>

              {hasActiveDetailFilter && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedTier('ALL');
                    setSelectedSetor('ALL');
                    setSelectedEstilo('ALL');
                    setSearchTerm('');
                    setPage(1);
                  }}
                  className="inline-flex h-8 items-center gap-1 rounded-full px-2.5 font-mono text-[10.5px] text-slate-400 hover:bg-white/10 hover:text-white whitespace-nowrap shrink-0"
                >
                  <X className="h-3 w-3" />
                  Limpar
                </button>
              )}
            </div>

            {/* Scrollable Row-by-Row Table */}
            <div className="flex-1 overflow-auto px-5 py-3">
              <div className="overflow-x-auto rounded-xl border border-white/[0.07]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 z-10">
                    <tr className="border-b border-white/[0.08] bg-[#0B0D11] font-mono text-[10px] tracking-wider text-slate-400">
                      <th className="px-3.5 py-2.5">{labelC}</th>
                      <th className="px-3.5 py-2.5">{labelD}</th>
                      <th className="px-3.5 py-2.5 text-right">{labelE}</th>
                      <th className="px-3.5 py-2.5 text-right">DIFERENÇA</th>
                      <th className="px-3.5 py-2.5 text-right">VALOR</th>
                      <th className="px-3.5 py-2.5">STATUS</th>
                      {expandedDetail && (
                        <>
                          <th className="px-3.5 py-2.5">{labelH}</th>
                          <th className="px-3.5 py-2.5">DATA</th>
                          <th className="px-3.5 py-2.5">PRAZO</th>
                          <th className="px-3.5 py-2.5 text-right">{labelF}</th>
                          <th className="px-3.5 py-2.5 text-right">{labelG}</th>
                          <th className="px-3.5 py-2.5 text-right">LINHA</th>
                        </>
                      )}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-white/[0.05] bg-[#0E1117]/60">
                    {pagedRows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={expandedDetail ? 12 : 6}
                          className="px-4 py-8 text-center text-xs text-slate-400"
                        >
                          Nenhum registro encontrado.
                        </td>
                      </tr>
                    ) : (
                      pagedRows.map((row, idx) => {
                        const meta = getTierMeta(row.tier);
                        const RowIcon = meta.Icon;
                        return (
                          <tr
                            key={`${row.rowNumber}-${row.sorter}-${row.setor}-${row.estilo}-${idx}`}
                            className="hover:bg-white/[0.03]"
                          >
                            <td className="px-3.5 py-2 font-mono text-xs font-semibold text-white whitespace-nowrap">
                              {row.setor}
                            </td>
                            <td className="max-w-[240px] truncate px-3.5 py-2 text-xs text-slate-200">
                              {row.estilo}
                            </td>
                            <td className="px-3.5 py-2 text-right font-mono text-[11px] text-slate-300 tabular-nums whitespace-nowrap">
                              {formatBrl(row.unitPrice)}
                            </td>
                            <td className="px-3.5 py-2 text-right font-mono text-xs font-semibold text-white tabular-nums whitespace-nowrap">
                              {formatSignedNumber(row.diff)}
                            </td>
                            <td className="px-3.5 py-2 text-right font-mono text-xs font-bold text-white tabular-nums whitespace-nowrap">
                              {formatBrl(row.totalValue)}
                            </td>
                            <td className="px-3.5 py-2 whitespace-nowrap">
                              <span
                                className={`inline-flex items-center gap-1 font-mono text-[10.5px] font-medium ${meta.textClass}`}
                              >
                                <RowIcon className="h-3 w-3 shrink-0" />
                                {meta.shortLabel}
                              </span>
                            </td>
                            {expandedDetail && (
                              <>
                                <td className="px-3.5 py-2 font-mono text-[11px] font-semibold text-slate-200 whitespace-nowrap">
                                  {row.sorter}
                                </td>
                                <td className="px-3.5 py-2 font-mono text-[11px] text-slate-300 tabular-nums whitespace-nowrap">
                                  {row.dateLabel}
                                </td>
                                <td className="px-3.5 py-2 font-mono text-[11px] text-slate-300 tabular-nums whitespace-nowrap">
                                  {row.ageLabel}
                                </td>
                                <td className="px-3.5 py-2 text-right font-mono text-cyan-300 tabular-nums whitespace-nowrap">
                                  {formatQty(row.colF)}
                                </td>
                                <td className="px-3.5 py-2 text-right font-mono text-violet-300 tabular-nums whitespace-nowrap">
                                  {formatQty(row.colG)}
                                </td>
                                <td className="px-3.5 py-2 text-right font-mono text-[11px] text-slate-400 tabular-nums whitespace-nowrap">
                                  #{row.rowNumber}
                                </td>
                              </>
                            )}
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Modal Pagination Footer */}
            {totalPages > 1 && (
              <div className="flex flex-wrap items-center justify-between gap-3 border-t border-white/[0.08] px-5 py-3 text-xs text-slate-400">
                <span className="font-mono text-[11px] tabular-nums">
                  Exibindo {pagedRows.length} de {formatPtBrNumber(filteredRows.length)} · Página{' '}
                  {safePage} de {totalPages}
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={safePage <= 1}
                    onClick={() => setPage((p) => Math.max(1, p - 1))}
                    className="rounded-full border border-white/15 px-3 py-1 font-mono text-[11px] text-slate-200 hover:bg-white/10 disabled:opacity-40 whitespace-nowrap shrink-0"
                  >
                    Anterior
                  </button>
                  <button
                    type="button"
                    disabled={safePage >= totalPages}
                    onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                    className="rounded-full border border-white/15 px-3 py-1 font-mono text-[11px] text-slate-200 hover:bg-white/10 disabled:opacity-40 whitespace-nowrap shrink-0"
                  >
                    Próxima
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>,
          document.body
        )}
    </div>
  );
};
