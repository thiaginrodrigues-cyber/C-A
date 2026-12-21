import React, { useEffect, useId, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  ArrowRightLeft,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  Download,
  Eye,
  FileSpreadsheet,
  Loader2,
  Minus,
  Search,
  ShieldAlert,
  TrendingDown,
  TrendingUp,
  Upload,
  X,
} from 'lucide-react';
import {
  GENERAL_STOCK_CATEGORIES,
  type GeneralStockCategory,
  type GeneralStockFileRecord,
  type GeneralStockMappingConfig,
} from '../types/warehouse';
import { exportRowsToXlsx, formatPtBrNumber } from '../utils/excelParser';
import {
  computePosicaoEstoqueLowIlpnComparison,
  exportGeneralStockPositionToExcel,
  MIN_ILPN_PER_PLT,
} from '../utils/generalStockPositionExcelExport';
import { exportGeneralStockMappingToExcel } from '../utils/tabExcelExport';
import {
  extractGeneralStockReportAnalytics,
  GENERAL_STOCK_CATEGORY_COLORS,
  getReportDefaultIsoDate,
  normalizePlainText,
  resolveEffectiveGeneralStockCategory,
  transformAnalyticsToMacroView,
} from '../utils/generalStockEngine';
import { formatIsoDatePtBr } from '../utils/snapshotStorage';
import {
  ACTIVE_TIME_ALERT_ORDER,
  TIME_ALERT_TIER_META,
  type ActiveTimeAlertTier,
} from '../utils/timeAlertTiers';
import { DateMultiPicker, type AvailableDateOption } from './DateMultiPicker';
import {
  GeneralStock3DBarChart,
  type GeneralStockMetricKey,
} from './GeneralStock3DBarChart';
import { GeneralStockHistoryView } from './GeneralStockHistoryView';

interface GeneralStockDashboardProps {
  reports: GeneralStockFileRecord[];
  activeReport: GeneralStockFileRecord | null;
  mapping: GeneralStockMappingConfig | null;
  historyReports?: GeneralStockFileRecord[];
  activeSubTab?: 'overview' | 'history';
  onSelectReport: (reportId: string) => void;
  onRequestUploadReport: () => void;
  onRequestUploadMapping: () => void;
  onEnsureReportDetail?: (report: GeneralStockFileRecord) => Promise<GeneralStockFileRecord | null>;
  isLoadingReportDetail?: boolean;
  readOnly?: boolean;
  accentHex?: string;
  accentSoftHex?: string;
}

function formatQty(val: number): string {
  const hasDecimals = Math.abs(val % 1) > 0.001;
  return formatPtBrNumber(val, hasDecimals ? 2 : 0);
}

function formatDiffQty(val: number): string {
  const abs = Math.abs(val);
  const hasDecimals = Math.abs(abs % 1) > 0.001;
  const formatted = formatPtBrNumber(abs, hasDecimals ? 2 : 0);
  if (val < -0.0001) return `−${formatted}`;
  return formatted;
}

export const GeneralStockDashboard: React.FC<GeneralStockDashboardProps> = ({
  reports,
  activeReport,
  mapping,
  historyReports,
  activeSubTab = 'overview',
  onSelectReport,
  onRequestUploadReport,
  onRequestUploadMapping,
  onEnsureReportDetail,
  isLoadingReportDetail = false,
  readOnly = false,
  accentHex = '#3B82F6',
  accentSoftHex = '#60A5FA',
}) => {
  const uid = useId();
  const [selectedPhase, setSelectedPhase] = useState<GeneralStockCategory | null>(null);
  const [selectedTier, setSelectedTier] = useState<'ALL' | ActiveTimeAlertTier>('ALL');
  const [activeMetric, setActiveMetric] = useState<GeneralStockMetricKey>('totalL');
  const [positionSearch, setPositionSearch] = useState('');
  const [showOnlyActiveCards, setShowOnlyActiveCards] = useState(true);
  const [hoveredSegment, setHoveredSegment] = useState<string | null>(null);
  const [auditCategoryKey, setAuditCategoryKey] = useState<GeneralStockCategory | null>(null);
  const [mappingModalOpen, setMappingModalOpen] = useState(false);
  const [mappingSearch, setMappingSearch] = useState('');
  const [mappingCatFilter, setMappingCatFilter] = useState<string>('ALL');
  const [modalTierKey, setModalTierKey] = useState<ActiveTimeAlertTier | null>(null);
  const [tierModalSearch, setTierModalSearch] = useState('');
  const [tierModalPhaseFilter, setTierModalPhaseFilter] = useState<GeneralStockCategory | 'ALL'>('ALL');
  const [isExportingPositionExcel, setIsExportingPositionExcel] = useState(false);
  const [isLoadingPreviousReportDetail, setIsLoadingPreviousReportDetail] = useState(false);
  const [lowIlpnSearch, setLowIlpnSearch] = useState('');
  const [showLowIlpnTable, setShowLowIlpnTable] = useState(true);
  const [showAllLowIlpnRows, setShowAllLowIlpnRows] = useState(false);

  const openTierModal = (tierKey: ActiveTimeAlertTier) => {
    setTierModalSearch('');
    setTierModalPhaseFilter('ALL');
    setModalTierKey(tierKey);
  };

  useEffect(() => {
    if (!modalTierKey) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setModalTierKey(null);
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [modalTierKey]);

  const effectiveReport = useMemo(() => {
    return activeReport || (reports && reports.length > 0 ? reports[reports.length - 1] : null);
  }, [activeReport, reports]);

  const previousReport = useMemo(() => {
    if (!effectiveReport) return null;
    const pool = historyReports && historyReports.length > 0 ? historyReports : reports || [];
    const currentIso = getReportDefaultIsoDate(effectiveReport);
    let best: GeneralStockFileRecord | null = null;
    let bestIso = '';

    for (const r of pool) {
      if (!r || r.id === effectiveReport.id) continue;
      const iso = getReportDefaultIsoDate(r);
      if (!iso || iso >= currentIso) continue;
      if (!best || iso > bestIso) {
        best = r;
        bestIso = iso;
      } else if (iso === bestIso) {
        const currHasDetail = Boolean(
          r.pltIlpnPacked || r.workbook?.sheets?.[r.selectedSheetIndex ?? 0]?.rows?.length
        );
        const bestHasDetail = Boolean(
          best.pltIlpnPacked || best.workbook?.sheets?.[best.selectedSheetIndex ?? 0]?.rows?.length
        );
        if (
          (currHasDetail && !bestHasDetail) ||
          (currHasDetail === bestHasDetail && (r.uploadedAtIso || '') > (best.uploadedAtIso || ''))
        ) {
          best = r;
        }
      }
    }
    return best;
  }, [effectiveReport, historyReports, reports]);

  const onEnsureReportDetailRef = useRef(onEnsureReportDetail);
  onEnsureReportDetailRef.current = onEnsureReportDetail;
  const attemptedDetailSigRef = useRef<string>('');
  const attemptedPrevDetailSigRef = useRef<string>('');

  useEffect(() => {
    const ensureFn = onEnsureReportDetailRef.current;
    if (!effectiveReport || !ensureFn) return;
    if (!effectiveReport.cloudDetailMeta || effectiveReport.cloudDetailMeta.chunkCount <= 0) return;
    const hasRawSheetRows = Boolean(
      effectiveReport.workbook?.sheets?.[effectiveReport.selectedSheetIndex ?? 0]?.rows?.length
    );
    const firstPackedLine = effectiveReport.pltIlpnPacked
      ? effectiveReport.pltIlpnPacked.slice(
          0,
          effectiveReport.pltIlpnPacked.indexOf('\n') >= 0
            ? effectiveReport.pltIlpnPacked.indexOf('\n')
            : undefined
        )
      : '';
    const hasFullPackedIndex = firstPackedLine.split('\t').length >= 10;
    if (hasRawSheetRows || hasFullPackedIndex) return;
    const attemptKey = `${effectiveReport.id}::${effectiveReport.cloudDetailMeta.sig}`;
    if (attemptedDetailSigRef.current === attemptKey) return;
    attemptedDetailSigRef.current = attemptKey;
    void ensureFn(effectiveReport);
  }, [
    effectiveReport?.id,
    effectiveReport?.cloudDetailMeta?.sig,
    effectiveReport?.pltIlpnPacked,
  ]);

  // Hidrata sob demanda o relatório do dia anterior ao abrir o olho da "Posição de estoque"
  useEffect(() => {
    const ensureFn = onEnsureReportDetailRef.current;
    if (auditCategoryKey !== 'Posição de estoque' || !previousReport || !ensureFn) return;
    if (!previousReport.cloudDetailMeta || previousReport.cloudDetailMeta.chunkCount <= 0) return;
    const hasRawSheetRows = Boolean(
      previousReport.workbook?.sheets?.[previousReport.selectedSheetIndex ?? 0]?.rows?.length
    );
    const hasPackedIndex = Boolean(previousReport.pltIlpnPacked && previousReport.pltIlpnPacked.trim() !== '');
    if (hasRawSheetRows || hasPackedIndex) return;
    const attemptKey = `${previousReport.id}::${previousReport.cloudDetailMeta.sig}`;
    if (attemptedPrevDetailSigRef.current === attemptKey) return;
    attemptedPrevDetailSigRef.current = attemptKey;
    let cancelled = false;
    setIsLoadingPreviousReportDetail(true);
    void ensureFn(previousReport).finally(() => {
      if (!cancelled) setIsLoadingPreviousReportDetail(false);
    });
    return () => {
      cancelled = true;
    };
  }, [
    auditCategoryKey,
    previousReport?.id,
    previousReport?.cloudDetailMeta?.sig,
    previousReport?.pltIlpnPacked,
  ]);

  const reportKey = effectiveReport?.id || '';
  const [dateSelectionState, setDateSelectionState] = useState<{
    reportKey: string;
    keys: string[];
  }>({ reportKey, keys: [] });
  const selectedDateKeys =
    dateSelectionState.reportKey === reportKey ? dateSelectionState.keys : [];
  const setSelectedDateKeys = (nextKeys: string[]) =>
    setDateSelectionState({ reportKey, keys: nextKeys });

  const [viewMode, setViewMode] = useState<'macro' | 'detailed'>('macro');

  const baseAnalytics = useMemo(() => {
    if (!effectiveReport) return null;
    const an = extractGeneralStockReportAnalytics(effectiveReport, mapping);
    return viewMode === 'macro' ? transformAnalyticsToMacroView(an) : an;
  }, [effectiveReport, mapping, viewMode]);

  const rawAnalytics = useMemo(() => {
    if (!effectiveReport) return null;
    return extractGeneralStockReportAnalytics(effectiveReport, mapping, {
      selectedDateKeys,
      tierFilter: selectedTier,
    });
  }, [effectiveReport, mapping, selectedDateKeys, selectedTier]);

  const analytics = useMemo(() => {
    if (!rawAnalytics) return null;
    if (viewMode === 'macro') {
      return transformAnalyticsToMacroView(rawAnalytics);
    }
    return rawAnalytics;
  }, [rawAnalytics, viewMode]);

  const searchedCategories = useMemo(() => {
    if (!analytics || !analytics.categories) return [];
    const q = normalizePlainText(positionSearch);
    if (!q) return analytics.categories || [];
    return (analytics.categories || []).filter((c) => {
      if (!c) return false;
      if (normalizePlainText(c.category || '').includes(q)) return true;
      return (c.variations || []).some((v) => normalizePlainText(v?.rawPosition || '').includes(q));
    });
  }, [analytics, positionSearch]);

  const cardCategories = useMemo(() => {
    const base = showOnlyActiveCards
      ? (searchedCategories || []).filter(
          (c) => (c?.rowCount ?? 0) > 0 || c?.category === selectedPhase
        )
      : (searchedCategories || []);
    const list = base.length > 0 ? [...base] : [...(searchedCategories || [])];
    list.sort((a, b) => {
      if (activeMetric === 'totalM') return Math.abs(b?.totalM ?? 0) - Math.abs(a?.totalM ?? 0);
      if (activeMetric === 'diff') return Math.abs(b?.diff ?? 0) - Math.abs(a?.diff ?? 0);
      return Math.abs(b?.totalL ?? 0) - Math.abs(a?.totalL ?? 0);
    });
    return list;
  }, [searchedCategories, showOnlyActiveCards, selectedPhase, activeMetric]);

  const focusedCategoryObj = useMemo(() => {
    if (!selectedPhase || !analytics?.categories) return null;
    return (analytics.categories || []).find((c) => c?.category === selectedPhase) || null;
  }, [selectedPhase, analytics]);

  const availableDays: AvailableDateOption[] = useMemo(() => {
    if (baseAnalytics && (baseAnalytics.availableDays || []).length > 0) {
      return (baseAnalytics.availableDays || []).map((d) => ({
        key: d.key,
        label: d.label,
        sortValue: d.sortValue ?? 0,
        isCalendarDate: Boolean(d.isCalendarDate),
      }));
    }
    return (reports || []).map((r) => {
      const iso = getReportDefaultIsoDate(r);
      return {
        key: iso,
        label: formatIsoDatePtBr(iso),
        sortValue: Number(iso.replace(/-/g, '')) || 0,
        isCalendarDate: /^\d{4}-\d{2}-\d{2}$/.test(iso),
      };
    });
  }, [baseAnalytics, reports]);

  const auditCategory = useMemo(() => {
    if (!auditCategoryKey || !analytics?.categories) return null;
    return (analytics.categories || []).find((c) => c?.category === auditCategoryKey) || null;
  }, [auditCategoryKey, analytics]);

  const posicaoLowIlpnComparison = useMemo(() => {
    if (auditCategory?.category !== 'Posição de estoque' || !effectiveReport) return null;
    return computePosicaoEstoqueLowIlpnComparison(effectiveReport, previousReport, mapping, {
      selectedDateKeys,
    });
  }, [auditCategory?.category, effectiveReport, previousReport, mapping, selectedDateKeys]);

  const filteredLowIlpnPlts = useMemo(() => {
    if (!posicaoLowIlpnComparison) return [];
    const list = posicaoLowIlpnComparison.current.belowMinPlts;
    const q = normalizePlainText(lowIlpnSearch);
    if (!q) return list;
    return list.filter(
      (item) =>
        normalizePlainText(item.plt).includes(q) ||
        normalizePlainText(item.primaryPosition).includes(q) ||
        normalizePlainText(item.primaryRua).includes(q) ||
        item.positions.some((p) => normalizePlainText(p).includes(q))
    );
  }, [posicaoLowIlpnComparison, lowIlpnSearch]);

  const filteredMappingRules = useMemo(() => {
    if (!mapping) return [];
    const q = normalizePlainText(mappingSearch);
    return mapping.rules
      .map((r) => {
        const effCat =
          resolveEffectiveGeneralStockCategory(r.variation, r.category) || r.category;
        return effCat === r.category ? r : { ...r, category: effCat };
      })
      .filter((r) => {
        if (mappingCatFilter !== 'ALL' && r.category !== mappingCatFilter) return false;
        if (q && !r.normalizedKey.includes(q) && !normalizePlainText(r.category).includes(q)) {
          return false;
        }
        return true;
      });
  }, [mapping, mappingSearch, mappingCatFilter]);

  const mappingCategoryCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const cat of GENERAL_STOCK_CATEGORIES) counts.set(cat, 0);
    if (mapping) {
      for (const r of mapping.rules) {
        const effCat =
          resolveEffectiveGeneralStockCategory(r.variation, r.category) || r.category;
        counts.set(effCat, (counts.get(effCat) || 0) + 1);
      }
    }
    return counts;
  }, [mapping]);

  // De/Para saved without any Relatório de Estoque CDA uploaded yet
  if (!effectiveReport || !analytics) {
    return (
      <div className="space-y-6">
        <div
          className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/65 p-6 sm:p-8 backdrop-blur-md"
          style={{ '--beam-delay': '0s', '--beam-speed': '7.5s' } as React.CSSProperties}
        >
          <div className="flex flex-wrap items-start justify-between gap-4 border-b border-white/[0.08] pb-5">
            <div className="space-y-1.5">
              <div className="inline-flex items-center gap-2 font-mono text-[11px] font-semibold tracking-wider text-emerald-300">
                <CheckCircle2 className="h-4 w-4" />
                <span>DE/PARA GRAVADO</span>
              </div>
              <h1 className="text-xl font-bold tracking-tight text-white sm:text-2xl">
                Gestão - Posições Transitórias
              </h1>
              <p className="text-sm text-slate-300">
                {formatPtBrNumber(mapping?.rules.length || 0)} endereços vinculados. Anexe o{' '}
                <strong className="text-white">Relatório de Estoque CDA</strong> para exibir o painel consolidado.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2.5 shrink-0">
              {mapping && (
                <>
                  <button
                    type="button"
                    onClick={() => setMappingModalOpen(true)}
                    className="inline-flex items-center gap-2 rounded-full border border-white/15 bg-white/[0.06] px-4 py-2 font-mono text-[11px] font-medium text-slate-200 transition-colors hover:bg-white/[0.12] whitespace-nowrap shrink-0"
                  >
                    <ArrowRightLeft className="h-3.5 w-3.5" />
                    Ver De/Para ({mapping.rules.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => exportGeneralStockMappingToExcel(mapping)}
                    className="inline-flex items-center gap-2 rounded-full border border-emerald-400/25 bg-emerald-500/12 px-4 py-2 font-mono text-[11px] font-medium text-emerald-200 transition-colors hover:bg-emerald-500/20 hover:text-white whitespace-nowrap shrink-0"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Exportar De/Para
                  </button>
                </>
              )}
              {!readOnly && (
                <button
                  type="button"
                  onClick={onRequestUploadReport}
                  className="inline-flex items-center gap-2 rounded-full px-5 py-2 font-mono text-[11px] font-semibold text-white transition-opacity hover:opacity-90 whitespace-nowrap shrink-0"
                  style={{ backgroundColor: accentHex }}
                >
                  <Upload className="h-3.5 w-3.5" />
                  Anexar Relatório de Estoque CDA
                </button>
              )}
            </div>
          </div>

          <div className="mt-5 grid grid-cols-2 gap-2 sm:grid-cols-3 lg:grid-cols-4">
            {GENERAL_STOCK_CATEGORIES.map((cat) => {
              const count = mappingCategoryCounts.get(cat) || 0;
              return (
                <div
                  key={cat}
                  className="flex items-center justify-between gap-2 rounded-xl border border-white/[0.07] bg-[#0B0D11]/70 px-3.5 py-2"
                >
                  <span className="flex items-center gap-2 min-w-0">
                    <span
                      className="h-2 w-2 rounded-full shrink-0"
                      style={{ backgroundColor: GENERAL_STOCK_CATEGORY_COLORS[cat] }}
                    />
                    <span className="truncate text-xs text-slate-100">{cat}</span>
                  </span>
                  <span className="font-mono text-[11px] font-semibold text-slate-400 tabular-nums shrink-0">
                    {count}
                  </span>
                </div>
              );
            })}
          </div>
        </div>

        {mappingModalOpen && mapping && (
          <MappingViewerModal
            mapping={mapping}
            search={mappingSearch}
            onSearchChange={setMappingSearch}
            catFilter={mappingCatFilter}
            onCatFilterChange={setMappingCatFilter}
            filteredRules={filteredMappingRules}
            categoryCounts={mappingCategoryCounts}
            readOnly={readOnly}
            onUploadNew={onRequestUploadMapping}
            onClose={() => setMappingModalOpen(false)}
            accentHex={accentHex}
          />
        )}
      </div>
    );
  }

  if (activeSubTab === 'history') {
    return (
      <>
        <GeneralStockHistoryView
          reports={historyReports && historyReports.length > 0 ? historyReports : reports}
          mapping={mapping}
          onRequestUploadReport={onRequestUploadReport}
          readOnly={readOnly}
          accentHex={accentHex}
          accentSoftHex={accentSoftHex}
        />

        {mappingModalOpen && mapping && (
          <MappingViewerModal
            mapping={mapping}
            search={mappingSearch}
            onSearchChange={setMappingSearch}
            catFilter={mappingCatFilter}
            onCatFilterChange={setMappingCatFilter}
            filteredRules={filteredMappingRules}
            categoryCounts={mappingCategoryCounts}
            readOnly={readOnly}
            onUploadNew={() => {
              setMappingModalOpen(false);
              onRequestUploadMapping();
            }}
            onClose={() => setMappingModalOpen(false)}
            accentHex={accentHex}
          />
        )}
      </>
    );
  }

  const hasActiveFilters =
    selectedDateKeys.length > 0 ||
    selectedPhase !== null ||
    selectedTier !== 'ALL' ||
    positionSearch.trim() !== '';

  const reportIso = getReportDefaultIsoDate(effectiveReport);
  const activeDistribution = (analytics?.categories || []).filter((c) => (c?.totalL ?? 0) > 0);
  const totalPositiveL = activeDistribution.reduce((acc, c) => acc + (c?.totalL ?? 0), 0);

  // Hero totals dynamically reflect the focused FASE or the overall scope (respecting search)
  const heroTotalL = focusedCategoryObj
    ? (focusedCategoryObj.totalL ?? 0)
    : positionSearch.trim()
      ? (searchedCategories || []).reduce((acc, c) => acc + (c?.totalL ?? 0), 0)
      : (analytics?.totals?.totalL ?? 0);
  const heroTotalM = focusedCategoryObj
    ? (focusedCategoryObj.totalM ?? 0)
    : positionSearch.trim()
      ? (searchedCategories || []).reduce((acc, c) => acc + (c?.totalM ?? 0), 0)
      : (analytics?.totals?.totalM ?? 0);
  const heroDiff = heroTotalL - heroTotalM;

  const exportCategories = focusedCategoryObj
    ? [focusedCategoryObj]
    : (searchedCategories || []);

  const handleExportSummary = () => {
    const rows: (string | number)[][] = [
      [
        'FASE',
        analytics?.headers?.colL || 'Coluna L',
        analytics?.headers?.colM || 'Coluna M',
        analytics?.headers?.colN || 'Diferença',
        '% Participação',
        'Qtd Linhas',
      ],
    ];
    for (const c of exportCategories) {
      if (!c) continue;
      rows.push([
        c.category || '',
        c.totalL ?? 0,
        c.totalM ?? 0,
        c.diff ?? 0,
        Number((c.shareL ?? 0).toFixed(2)),
        c.rowCount ?? 0,
      ]);
    }
    rows.push([
      selectedPhase ? `Total (${selectedPhase})` : 'Total Geral',
      heroTotalL,
      heroTotalM,
      heroDiff,
      Number(
        exportCategories.reduce((acc, c) => acc + (c?.shareL ?? 0), 0).toFixed(2)
      ),
      exportCategories.reduce((acc, c) => acc + (c?.rowCount ?? 0), 0),
    ]);
    exportRowsToXlsx(`estoque_geral_${reportIso}.xlsx`, 'Estoque Geral', rows);
  };

  const handleExportAuditPositionExcel = async () => {
    if (!auditCategory || !effectiveReport || isExportingPositionExcel) return;
    setIsExportingPositionExcel(true);
    try {
      const filterParts: string[] = [];
      if (selectedTier !== 'ALL') {
        filterParts.push(`Prazo: ${TIME_ALERT_TIER_META[selectedTier].title}`);
      }
      if (selectedDateKeys.length > 0) {
        filterParts.push(
          selectedDateKeys.length === 1
            ? `Data: ${formatIsoDatePtBr(selectedDateKeys[0])}`
            : `Datas: ${selectedDateKeys.length} selecionadas`
        );
      }
      if (positionSearch.trim()) {
        filterParts.push(`Busca: "${positionSearch.trim()}"`);
      }

      let reportForExport = effectiveReport;
      if (
        onEnsureReportDetail &&
        effectiveReport.cloudDetailMeta &&
        effectiveReport.cloudDetailMeta.chunkCount > 0 &&
        !effectiveReport.pltIlpnPacked
      ) {
        const hydrated = await onEnsureReportDetail(effectiveReport);
        if (hydrated) {
          reportForExport = hydrated;
        }
      }

      let previousReportForExport = previousReport;
      if (
        auditCategory.category === 'Posição de estoque' &&
        previousReport &&
        onEnsureReportDetail &&
        previousReport.cloudDetailMeta &&
        previousReport.cloudDetailMeta.chunkCount > 0 &&
        !previousReport.pltIlpnPacked &&
        !(previousReport.workbook?.sheets?.[previousReport.selectedSheetIndex ?? 0]?.rows?.length)
      ) {
        const hydratedPrev = await onEnsureReportDetail(previousReport);
        if (hydratedPrev) {
          previousReportForExport = hydratedPrev;
        }
      }

      await exportGeneralStockPositionToExcel({
        category: auditCategory,
        report: reportForExport,
        previousReport:
          auditCategory.category === 'Posição de estoque' ? previousReportForExport : null,
        mapping,
        viewMode,
        reportDateLabel: formatIsoDatePtBr(reportIso),
        headers: analytics?.headers || {
          pos: 'Posição (Col. C)',
          colL: 'Coluna L',
          colM: 'Coluna M',
          colN: 'Diferença (L − M)',
        },
        activeFilterLabel:
          filterParts.length > 0 ? filterParts.join(' · ') : 'Filtro: Todos os registros',
        selectedDateKeys,
        selectedTier,
      });
    } catch (err) {
      console.error('Erro ao exportar relatório de posição para Excel:', err);
    } finally {
      setIsExportingPositionExcel(false);
    }
  };

  return (
    <div className="space-y-8">
      {/* Floating Open Command Bar (No enclosing box) */}
      <div className="relative z-30 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="inline-flex rounded-full border border-white/15 bg-[#0B0E14]/80 p-1 font-mono text-[11px]">
            <button
              type="button"
              onClick={() => setViewMode('macro')}
              className={`rounded-full px-4 py-1.5 transition-all ${
                viewMode === 'macro'
                  ? 'bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] font-semibold text-[#11151C] shadow-[0_0_16px_rgba(227,184,104,0.22)]'
                  : 'text-slate-300 hover:text-white'
              }`}
            >
              Visão Macro-Posições
            </button>
            <button
              type="button"
              onClick={() => setViewMode('detailed')}
              className={`rounded-full px-4 py-1.5 transition-all ${
                viewMode === 'detailed'
                  ? 'bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] font-semibold text-[#11151C] shadow-[0_0_16px_rgba(227,184,104,0.22)]'
                  : 'text-slate-300 hover:text-white'
              }`}
            >
              Visão Detalhada
            </button>
          </div>

          <DateMultiPicker
            availableDays={availableDays}
            selectedDateKeys={selectedDateKeys}
            onChange={setSelectedDateKeys}
            accentHex={accentHex}
          />

          <div className="relative">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              id={`${uid}-position-search`}
              name="general-stock-position-search"
              type="text"
              value={positionSearch}
              onChange={(e) => setPositionSearch(e.target.value)}
              placeholder="Filtrar posição..."
              aria-label="Filtrar posição"
              className="h-8 w-44 rounded-full bg-white/[0.045] pl-8 pr-7 text-[11.5px] text-slate-100 placeholder:text-slate-500 backdrop-blur-md transition-colors focus:bg-white/[0.08] focus:outline-none sm:w-52"
            />
            {positionSearch && (
              <button
                type="button"
                onClick={() => setPositionSearch('')}
                aria-label="Limpar busca"
                className="absolute right-2 top-1/2 -translate-y-1/2 rounded-full p-0.5 text-slate-400 hover:text-white"
              >
                <X className="h-3 w-3" />
              </button>
            )}
          </div>

          {hasActiveFilters && (
            <button
              type="button"
              onClick={() => {
                setSelectedDateKeys([]);
                setSelectedPhase(null);
                setSelectedTier('ALL');
                setPositionSearch('');
              }}
              className="inline-flex h-8 items-center gap-1 rounded-full bg-white/[0.05] px-3 font-mono text-[10.5px] text-slate-300 backdrop-blur-md transition-colors hover:bg-white/[0.1] hover:text-white whitespace-nowrap shrink-0"
            >
              <X className="h-3 w-3" />
              Limpar
            </button>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {(reports || []).length > 1 && (
            <select
              id={`${uid}-report-select`}
              name="general-stock-report-select"
              aria-label="Selecionar data do Relatório de Estoque CDA"
              value={effectiveReport?.id || ''}
              onChange={(e) => onSelectReport(e.target.value)}
              className="h-8 rounded-full bg-white/[0.045] px-3.5 font-mono text-[10.5px] text-slate-200 backdrop-blur-md focus:bg-white/[0.08] focus:outline-none"
            >
              {(reports || []).map((r) => (
                <option key={r.id} value={r.id} className="bg-[#0E1117]">
                  {formatIsoDatePtBr(getReportDefaultIsoDate(r))}
                </option>
              ))}
            </select>
          )}

          {(() => {
            const mappingRuleCount = mapping?.rules?.length ?? 0;
            const hasActiveMapping = mappingRuleCount > 0;
            return (
              <>
                {(!readOnly || hasActiveMapping) && (
                <button
                  type="button"
                  onClick={() =>
                    hasActiveMapping ? setMappingModalOpen(true) : onRequestUploadMapping()
                  }
                  className={`inline-flex h-8 items-center gap-1.5 rounded-full px-3.5 font-mono text-[10.5px] backdrop-blur-md transition-colors whitespace-nowrap shrink-0 ${
                    hasActiveMapping
                      ? 'bg-emerald-500/12 text-emerald-200 hover:bg-emerald-500/20'
                      : 'bg-amber-500/12 text-amber-200 hover:bg-amber-500/20'
                  }`}
                >
                  <ArrowRightLeft className="h-3 w-3" />
                  <span>
                    {hasActiveMapping
                      ? `De/Para (${formatPtBrNumber(mappingRuleCount)})`
                      : 'Anexar De/Para'}
                  </span>
                </button>
                )}

                {hasActiveMapping && mapping && (
                  <button
                    type="button"
                    onClick={() => exportGeneralStockMappingToExcel(mapping)}
                    className="inline-flex h-8 items-center gap-1.5 rounded-full border border-emerald-400/25 bg-emerald-500/10 px-3.5 font-mono text-[10.5px] text-emerald-200 backdrop-blur-md transition-colors hover:bg-emerald-500/20 hover:text-white whitespace-nowrap shrink-0"
                    title="Exportar tabela De/Para completa para Excel (.xlsx)"
                  >
                    <Download className="h-3 w-3" />
                    Exportar De/Para
                  </button>
                )}
              </>
            );
          })()}

          <button
            type="button"
            onClick={handleExportSummary}
            className="inline-flex h-8 items-center gap-1.5 rounded-full bg-white/[0.045] px-3.5 font-mono text-[10.5px] text-slate-200 backdrop-blur-md transition-colors hover:bg-white/[0.1] hover:text-white whitespace-nowrap shrink-0"
          >
            <Download className="h-3 w-3" />
            Exportar
          </button>
        </div>
      </div>

      {/* Discreet active status indicator when De/Para is loaded (> 0 positions), or warning banner if missing */}
      {(mapping?.rules?.length ?? 0) > 0 ? (
        <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-[11px] text-slate-400">
          <button
            type="button"
            onClick={() => setMappingModalOpen(true)}
            className="inline-flex items-center gap-2 rounded-full border border-emerald-500/20 bg-emerald-500/[0.07] px-3 py-1 font-mono text-[10.5px] text-emerald-300/90 transition-colors hover:border-emerald-400/35 hover:bg-emerald-500/15 hover:text-emerald-200"
            title="Clique para visualizar ou atualizar o mapeamento De/Para"
          >
            <span className="h-1.5 w-1.5 rounded-full bg-emerald-400" />
            <span>
              De/Para ativo: {formatPtBrNumber(mapping?.rules?.length ?? 0)} posições
            </span>
          </button>
          {!readOnly && (
            <button
              type="button"
              onClick={onRequestUploadMapping}
              className="inline-flex items-center gap-1 rounded-full px-2.5 py-1 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-slate-200"
            >
              <Upload className="h-2.5 w-2.5" />
              Atualizar De/Para
            </button>
          )}
        </div>
      ) : (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl bg-amber-500/10 px-4 py-3 text-xs text-amber-100 backdrop-blur-md">
          <div className="flex items-center gap-2 min-w-0">
            <AlertTriangle className="h-4 w-4 shrink-0 text-amber-300" />
            <span>
              Anexe o arquivo <strong className="text-white">Gestão - Posições Transitórias</strong> para completar o vínculo das posições.
            </span>
          </div>
          {!readOnly && (
            <button
              type="button"
              onClick={onRequestUploadMapping}
              className="inline-flex items-center gap-1.5 rounded-full px-4 py-1.5 font-mono text-[10.5px] font-semibold text-white transition-opacity hover:opacity-90 whitespace-nowrap shrink-0"
              style={{ backgroundColor: accentHex }}
            >
              <Upload className="h-3 w-3" />
              Anexar De/Para
            </button>
          )}
        </div>
      )}

      {/* Floating Executive Hero Metrics (Zero enclosure box, Zero divider lines) */}
      <div className="relative z-20 space-y-5">
        {focusedCategoryObj && (
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-400">
              <span className="font-semibold text-white">{focusedCategoryObj.category}</span>
              <span aria-hidden="true">·</span>
              <span className="font-mono text-[11px] tabular-nums">
                {(focusedCategoryObj.shareL ?? 0).toLocaleString('pt-BR', {
                  minimumFractionDigits: 1,
                  maximumFractionDigits: 1,
                })}
                % do total
              </span>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setAuditCategoryKey(focusedCategoryObj.category)}
                className="inline-flex h-7 items-center gap-1.5 rounded-full bg-white/[0.08] px-3 font-mono text-[10.5px] text-slate-100 backdrop-blur-md transition-colors hover:bg-white/[0.15] whitespace-nowrap shrink-0"
              >
                <Eye className="h-3 w-3" />
                Detalhar
              </button>
              <button
                type="button"
                onClick={() => setSelectedPhase(null)}
                className="inline-flex h-7 items-center gap-1 rounded-full bg-white/[0.04] px-3 font-mono text-[10.5px] text-slate-300 transition-colors hover:bg-white/[0.1] hover:text-white whitespace-nowrap shrink-0"
              >
                <X className="h-3 w-3" />
                Ver Total Geral
              </button>
            </div>
          </div>
        )}

        <div className="grid grid-cols-1 gap-6 sm:grid-cols-3 sm:gap-10">
          <div className="relative">
            <div className="text-[11px] font-medium tracking-wide text-cyan-300/90">
              <span className="block truncate" title={analytics?.headers?.colL || 'Coluna L'}>
                {analytics?.headers?.colL || 'Coluna L'}
              </span>
            </div>
            <div className="mt-1 font-mono text-3xl font-bold tracking-tight text-white tabular-nums sm:text-[36px]">
              {formatQty(heroTotalL)}
            </div>
          </div>

          <div className="relative">
            <div className="text-[11px] font-medium tracking-wide text-violet-300/90">
              <span className="block truncate" title={analytics?.headers?.colM || 'Coluna M'}>
                {analytics?.headers?.colM || 'Coluna M'}
              </span>
            </div>
            <div className="mt-1 font-mono text-3xl font-bold tracking-tight text-slate-100 tabular-nums sm:text-[36px]">
              {formatQty(heroTotalM)}
            </div>
          </div>

          <div className="relative">
            <div className="text-[11px] font-medium tracking-wide text-emerald-300/90">
              <span className="block truncate" title={analytics?.headers?.colN || 'Diferença (L − M)'}>
                {analytics?.headers?.colN || 'Diferença (L − M)'}
              </span>
            </div>
            <div
              className={`mt-1 font-mono text-3xl font-bold tracking-tight tabular-nums sm:text-[36px] ${
                heroDiff < -0.0001 ? 'text-red-300' : 'text-emerald-300'
              }`}
            >
              {formatDiffQty(heroDiff)}
            </div>
          </div>
        </div>

        {/* Floating Proportional Ribbon */}
        {totalPositiveL > 0 && (
          <div className="flex h-1.5 w-full overflow-hidden rounded-full bg-white/[0.04]">
            {activeDistribution.map((c) => {
              const pct = (c.totalL / totalPositiveL) * 100;
              if (pct < 0.15) return null;
              const dimmed =
                (selectedPhase && selectedPhase !== c.category) ||
                (hoveredSegment && hoveredSegment !== c.category);
              return (
                <button
                  key={c.category}
                  type="button"
                  onMouseEnter={() => setHoveredSegment(c.category)}
                  onMouseLeave={() => setHoveredSegment(null)}
                  onClick={() =>
                    setSelectedPhase((prev) =>
                      prev === c.category ? null : c.category
                    )
                  }
                  title={`${c.category}: ${formatQty(c.totalL)} (${pct.toFixed(1)}%)`}
                  className={`h-full cursor-pointer transition-opacity focus:outline-none ${
                    dimmed ? 'opacity-25' : 'opacity-95 hover:opacity-100'
                  }`}
                  style={{
                    width: `${pct}%`,
                    backgroundColor: c.color,
                  }}
                  aria-label={`Filtrar ${c.category}`}
                />
              );
            })}
          </div>
        )}
      </div>

      {/* Minimalist 3-Tier Time Alert Strip (PRAZOS) */}
      {analytics?.deadlineTiers && (
        <section aria-label="Alertas de prazo" className="space-y-2.5">
          <div className="flex items-center justify-between px-1">
            <h2 className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-400">
              PRAZOS POSIÇÕES TRANSITORIAS
            </h2>
            {selectedTier !== 'ALL' && (
              <button
                type="button"
                onClick={() => setSelectedTier('ALL')}
                className="inline-flex items-center gap-1 rounded-full bg-white/[0.06] px-2.5 py-0.5 font-mono text-[10px] text-slate-300 transition-colors hover:bg-white/[0.12] hover:text-white"
              >
                <X className="h-2.5 w-2.5" />
                Limpar prazo
              </button>
            )}
          </div>

          <div className="grid grid-cols-1 gap-3.5 md:grid-cols-3">
            {ACTIVE_TIME_ALERT_ORDER.map((tierKey) => {
              const meta = TIME_ALERT_TIER_META[tierKey];
              const stats =
                tierKey === 'decision_48h'
                  ? analytics.deadlineTiers?.decision48h
                  : tierKey === 'critical_7d'
                    ? analytics.deadlineTiers?.critical7d
                    : analytics.deadlineTiers?.adjustableOver7d;
              const isSelected = selectedTier === tierKey;
              const TierIcon =
                tierKey === 'decision_48h'
                  ? Clock
                  : tierKey === 'critical_7d'
                    ? AlertTriangle
                    : ShieldAlert;

              return (
                <button
                  key={tierKey}
                  type="button"
                  onClick={() => openTierModal(tierKey)}
                  className={`glow-card rounded-2xl border p-4 text-left backdrop-blur-md transition-colors cursor-pointer ${
                    isSelected
                      ? meta.activeBorderClass
                      : `${meta.borderClass} ${meta.bgClass}`
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span
                      className={`inline-flex items-center gap-1.5 font-mono text-[10.5px] font-semibold tracking-wider ${meta.textClass}`}
                    >
                      <TierIcon className="h-3.5 w-3.5 shrink-0" />
                      {meta.title}
                    </span>
                    <span className={`font-mono text-[9.5px] tracking-wider ${meta.textClass} opacity-90`}>
                      {meta.tag}
                    </span>
                  </div>

                  <div className="mt-2.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums">
                    {formatQty(stats?.diff ?? 0)}
                  </div>

                  <div className="mt-2 flex items-center justify-between gap-2 border-t border-white/[0.06] pt-2 font-mono text-[10.5px] text-slate-400 tabular-nums">
                    <span className="truncate">
                      {analytics?.headers?.colN || 'Diferença'}
                    </span>
                    <span className="truncate">
                      {(stats?.shareL ?? 0).toLocaleString('pt-BR', {
                        minimumFractionDigits: 1,
                        maximumFractionDigits: 1,
                      })}
                      %
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        </section>
      )}

      {/* Centerpiece: Floating Open-Air 3D Bar Stage */}
      <GeneralStock3DBarChart
        categories={searchedCategories}
        headers={analytics?.headers || { pos: 'Posição (Col. C)', colL: 'Coluna L', colM: 'Coluna M', colN: 'Diferença (L − M)' }}
        activeMetric={activeMetric}
        onMetricChange={setActiveMetric}
        selectedPhase={selectedPhase}
        hoveredPhase={hoveredSegment}
        onSelectPhase={setSelectedPhase}
        onHoverPhase={setHoveredSegment}
        onInspectCategory={(cat) => setAuditCategoryKey(cat.category)}
        accentHex={accentHex}
      />

      {/* Floating Glass Mini-Cards for Every Position (No divider lines, No top stripes) */}
      <section aria-label="Mini cards por posição" className="space-y-3.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2 text-xs text-slate-400">
            <span className="font-semibold text-slate-200">Posições</span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">
              {cardCategories.length}{' '}
              {cardCategories.length === 1 ? 'exibida' : 'exibidas'}
            </span>
          </div>

          <div className="flex items-center gap-2">
            {selectedPhase && (
              <button
                type="button"
                onClick={() => setSelectedPhase(null)}
                className="rounded-full bg-white/[0.07] px-3 py-1 text-[11px] font-medium text-slate-100 transition-colors hover:bg-white/[0.14] whitespace-nowrap shrink-0"
              >
                Todas ({(analytics?.categories || []).length})
              </button>
            )}
            <button
              type="button"
              onClick={() => setShowOnlyActiveCards((v) => !v)}
              className="rounded-full bg-white/[0.045] px-3 py-1 font-mono text-[10.5px] text-slate-300 backdrop-blur-md transition-colors hover:bg-white/[0.1] hover:text-white whitespace-nowrap shrink-0"
            >
              {showOnlyActiveCards ? 'Mostrar zeradas' : 'Ocultar zeradas'}
            </button>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-3.5 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5">
          {cardCategories.map((c) => {
            const isSelected = selectedPhase === c.category;
            const isHovered = hoveredSegment === c.category;
            const isDimmed = Boolean(selectedPhase && !isSelected && !isHovered);
            const isInactive = (c?.rowCount ?? 0) === 0;
            const isNeg = (c?.diff ?? 0) < -0.0001;

            const focalValue =
              activeMetric === 'totalM'
                ? (c?.totalM ?? 0)
                : activeMetric === 'diff'
                  ? (c?.diff ?? 0)
                  : (c?.totalL ?? 0);

            const focalLabel =
              activeMetric === 'totalM'
                ? (analytics?.headers?.colM || 'Coluna M')
                : activeMetric === 'diff'
                  ? (analytics?.headers?.colN || 'Diferença')
                  : (analytics?.headers?.colL || 'Coluna L');

            return (
              <div
                key={c.category}
                onMouseEnter={() => setHoveredSegment(c.category)}
                onMouseLeave={() => setHoveredSegment(null)}
                onClick={() =>
                  setSelectedPhase((prev) =>
                    prev === c.category ? null : c.category
                  )
                }
                role="button"
                tabIndex={0}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    setSelectedPhase((prev) =>
                      prev === c.category ? null : c.category
                    );
                  }
                }}
                className={`group relative cursor-pointer overflow-hidden rounded-2xl p-4 text-left backdrop-blur-md transition-all duration-200 focus:outline-none focus-visible:ring-2 focus-visible:ring-cyan-400 ${
                  isSelected
                    ? '-translate-y-1 bg-white/[0.09] shadow-[0_22px_45px_-15px_rgba(0,0,0,0.95)] ring-1 ring-white/25'
                    : isHovered
                      ? '-translate-y-1 bg-white/[0.065] shadow-[0_20px_42px_-16px_rgba(0,0,0,0.9)]'
                      : isInactive
                        ? 'bg-white/[0.018] opacity-50 shadow-[0_10px_24px_-16px_rgba(0,0,0,0.8)] hover:-translate-y-0.5 hover:opacity-85'
                        : 'bg-white/[0.032] shadow-[0_14px_34px_-16px_rgba(0,0,0,0.88)] hover:-translate-y-1 hover:bg-white/[0.06]'
                } ${isDimmed ? 'opacity-35 hover:opacity-85' : ''}`}
              >
                {/* Soft Radial Ambient Glow */}
                <div
                  className="pointer-events-none absolute -right-6 -top-6 h-20 w-20 rounded-full opacity-20 blur-xl transition-opacity duration-200 group-hover:opacity-40"
                  style={{ backgroundColor: c.color }}
                />

                {/* Header row: Name + Share + Quick Inspect */}
                <div className="relative flex items-center justify-between gap-1.5">
                  <span
                    className="truncate text-[12.5px] font-semibold text-slate-100"
                    title={c.category}
                  >
                    {c.category}
                  </span>

                  <div className="flex items-center gap-1 shrink-0">
                    <span className="font-mono text-[10.5px] text-slate-400 tabular-nums">
                      {(c?.shareL ?? 0).toLocaleString('pt-BR', {
                        minimumFractionDigits: 1,
                        maximumFractionDigits: 1,
                      })}
                      %
                    </span>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        setAuditCategoryKey(c.category);
                      }}
                      title={`Ver detalhes de ${c.category}`}
                      aria-label={`Ver detalhes de ${c.category}`}
                      className="rounded-full p-1 text-slate-500 opacity-70 transition-colors hover:bg-white/10 hover:text-white group-hover:opacity-100"
                    >
                      <Eye className="h-3 w-3" />
                    </button>
                  </div>
                </div>

                {/* Primary Floating Metric */}
                <div className="relative mt-3">
                  <div className="truncate text-[10px] font-medium text-slate-400">
                    {focalLabel}
                  </div>
                  <div
                    className={`mt-0.5 font-mono text-xl font-bold tracking-tight tabular-nums ${
                      activeMetric === 'diff' && isNeg
                        ? 'text-red-300'
                        : activeMetric === 'diff'
                          ? 'text-emerald-300'
                          : 'text-white'
                    }`}
                  >
                    {activeMetric === 'diff'
                      ? formatDiffQty(focalValue)
                      : formatQty(focalValue)}
                  </div>
                </div>

                {/* Clean Unlined Secondary Figures */}
                <div className="relative mt-3 flex items-center justify-between gap-2 font-mono text-[10px] tabular-nums">
                  <div className="min-w-0">
                    <span className="block truncate text-[9px] text-slate-500">
                      {activeMetric === 'totalM'
                        ? (analytics?.headers?.colL || 'Coluna L')
                        : (analytics?.headers?.colM || 'Coluna M')}
                    </span>
                    <span className="block truncate font-semibold text-violet-200/90">
                      {formatQty(activeMetric === 'totalM' ? (c?.totalL ?? 0) : (c?.totalM ?? 0))}
                    </span>
                  </div>
                  <div className="min-w-0 text-right">
                    <span className="block truncate text-[9px] text-slate-500">
                      {activeMetric === 'diff'
                        ? (analytics?.headers?.colL || 'Coluna L')
                        : (analytics?.headers?.colN || 'Diferença')}
                    </span>
                    <span
                      className={`block truncate font-semibold ${
                        activeMetric === 'diff'
                          ? 'text-cyan-200'
                          : isNeg
                            ? 'text-red-300'
                            : 'text-emerald-300'
                      }`}
                    >
                      {activeMetric === 'diff'
                        ? formatQty(c?.totalL ?? 0)
                        : formatDiffQty(c?.diff ?? 0)}
                    </span>
                  </div>
                </div>

                {/* Soft Floating Micro-Bar */}
                <div className="relative mt-3 h-1 w-full overflow-hidden rounded-full bg-white/[0.04]">
                  <div
                    className="h-full rounded-full transition-all duration-300"
                    style={{
                      width: `${Math.min(100, Math.max(c.totalL > 0 ? 4 : 0, c.shareL))}%`,
                      backgroundColor: c.color,
                      boxShadow: `0 0 10px ${c.color}`,
                    }}
                  />
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* Slide-Over Audit Drawer for a Main Position */}
      {auditCategory && (
        <div
          className="fixed inset-0 z-50 flex justify-end bg-black/60 backdrop-blur-[2px]"
          onClick={() => setAuditCategoryKey(null)}
        >
          <div
            className={`flex h-full w-full flex-col border-l border-white/10 bg-[#101217] text-slate-100 shadow-2xl ${
              auditCategory.category === 'Posição de estoque' ? 'max-w-3xl' : 'max-w-2xl'
            }`}
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between gap-4 border-b border-white/10 px-6 py-4">
              <div className="min-w-0">
                <p className="text-xs text-slate-400">Detalhamento por posição</p>
                <h3 className="mt-0.5 flex items-center gap-2 font-mono text-lg font-semibold text-white">
                  <span
                    className="inline-block h-2.5 w-2.5 shrink-0 rounded-full"
                    style={{ backgroundColor: auditCategory.color }}
                  />
                  <span className="truncate">{auditCategory.category}</span>
                </h3>
              </div>

              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={handleExportAuditPositionExcel}
                  disabled={
                    isExportingPositionExcel ||
                    ((auditCategory.variations?.length ?? 0) === 0 &&
                      (auditCategory.rows?.length ?? 0) === 0)
                  }
                  title="Exportar relatório completo desta posição em Excel (ordenado por quantidade do menor para o maior)"
                  className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-[#DFC48F]/35 bg-[#DFC48F]/12 px-3.5 font-mono text-[11px] font-semibold tracking-wider text-[#F3E1B9] transition-colors hover:border-[#DFC48F]/60 hover:bg-[#DFC48F]/20 hover:text-white disabled:cursor-not-allowed disabled:opacity-40 whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>{isExportingPositionExcel ? 'Gerando Excel...' : 'Exportar Excel'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => setAuditCategoryKey(null)}
                  aria-label="Fechar detalhamento"
                  className="flex h-9 w-9 items-center justify-center rounded-lg border border-white/10 text-slate-400 hover:bg-white/10 hover:text-white"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </div>

            {(() => {
              const hasRawSheetRows = Boolean(
                effectiveReport.workbook?.sheets?.[effectiveReport.selectedSheetIndex ?? 0]?.rows
                  ?.length
              );
              const firstPackedLine = effectiveReport.pltIlpnPacked
                ? effectiveReport.pltIlpnPacked.slice(
                    0,
                    effectiveReport.pltIlpnPacked.indexOf('\n') >= 0
                      ? effectiveReport.pltIlpnPacked.indexOf('\n')
                      : undefined
                  )
                : '';
              const hasFullPackedIndex = firstPackedLine.split('\t').length >= 10;
              if (hasRawSheetRows || hasFullPackedIndex) return null;
              if (isLoadingReportDetail) {
                return (
                  <div className="flex items-center gap-2.5 border-b border-[#56D0E8]/20 bg-[#56D0E8]/[0.07] px-6 py-2.5 text-[11.5px] text-[#8BE2EE]">
                    <Loader2 className="h-3.5 w-3.5 animate-spin shrink-0" />
                    <span>
                      Carregando detalhamento completo das posições,{' '}
                      <strong>PLT (P), ILPN (E), Commodities (G) e Departamento (K)</strong>...
                    </span>
                  </div>
                );
              }
              return (
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#DFC48F]/20 bg-[#DFC48F]/[0.07] px-6 py-2.5 text-[11.5px] text-[#F3E1B9]">
                  <span>
                    Arquivo importado antes da ativação completa de{' '}
                    <strong>PLT (P), ILPN (E), Commodities (G) e Departamento (K)</strong>. Reanexe
                    o relatório para incluí-los no Excel.
                  </span>
                  {!readOnly && (
                    <button
                      type="button"
                      onClick={() => {
                        setAuditCategoryKey(null);
                        onRequestUploadReport();
                      }}
                      className="inline-flex items-center gap-1.5 rounded-md border border-[#DFC48F]/40 bg-[#DFC48F]/15 px-2.5 py-1 font-mono text-[10.5px] font-semibold text-white transition-colors hover:bg-[#DFC48F]/25 whitespace-nowrap shrink-0"
                    >
                      <Upload className="h-3 w-3" />
                      Reanexar Relatório
                    </button>
                  )}
                </div>
              );
            })()}

            <div className="flex-1 space-y-6 overflow-auto p-6">
              {auditCategory.category === 'Posição de estoque' && posicaoLowIlpnComparison && (
                <div className="rounded-xl border border-white/10 bg-[#0B0D11]/90 p-4 space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <div className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-300">
                        PLTs ABAIXO DE {MIN_ILPN_PER_PLT} ILPN · COMPARATIVO DIÁRIO
                      </div>
                      <div className="mt-0.5 font-mono text-[10.5px] text-slate-500">
                        Mínimo operacional: {MIN_ILPN_PER_PLT} ILPNs/PLT · Redução = Positivo
                      </div>
                    </div>

                    {isLoadingPreviousReportDetail ? (
                      <span className="inline-flex items-center gap-1.5 rounded-md border border-cyan-400/25 bg-cyan-500/10 px-2.5 py-1 font-mono text-[10.5px] text-cyan-200">
                        <Loader2 className="h-3 w-3 animate-spin" />
                        Carregando dia anterior...
                      </span>
                    ) : posicaoLowIlpnComparison.trend === 'positive' ? (
                      <span className="inline-flex items-center gap-1.5 rounded-md border border-emerald-400/35 bg-emerald-500/15 px-2.5 py-1 font-mono text-[10.5px] font-semibold text-emerald-300">
                        <TrendingDown className="h-3.5 w-3.5" />
                        POSITIVO · Reduziu {formatPtBrNumber(Math.abs(posicaoLowIlpnComparison.delta ?? 0))} PLTs
                      </span>
                    ) : posicaoLowIlpnComparison.trend === 'negative' ? (
                      <span className="inline-flex items-center gap-1.5 rounded-md border border-rose-400/35 bg-rose-500/15 px-2.5 py-1 font-mono text-[10.5px] font-semibold text-rose-300">
                        <TrendingUp className="h-3.5 w-3.5" />
                        NEGATIVO · Aumentou +{formatPtBrNumber(Math.abs(posicaoLowIlpnComparison.delta ?? 0))} PLTs
                      </span>
                    ) : posicaoLowIlpnComparison.trend === 'neutral' ? (
                      <span className="inline-flex items-center gap-1.5 rounded-md border border-white/15 bg-white/[0.06] px-2.5 py-1 font-mono text-[10.5px] font-semibold text-slate-300">
                        <Minus className="h-3.5 w-3.5" />
                        ESTÁVEL · 0 variação
                      </span>
                    ) : null}
                  </div>

                  {/* 3 Cards de Comparativo: Dia Anterior | Data Atual | Variação */}
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                    {/* Dia Anterior */}
                    <div className="rounded-lg border border-white/[0.08] bg-[#131720] px-3.5 py-3">
                      <div className="flex items-center justify-between gap-2 font-mono text-[10px] tracking-wider text-slate-400">
                        <span>DIA ANTERIOR</span>
                        <span className="text-slate-500">
                          {posicaoLowIlpnComparison.previous
                            ? posicaoLowIlpnComparison.previous.dateLabel
                            : '—'}
                        </span>
                      </div>
                      {posicaoLowIlpnComparison.previous?.hasPltIlpnData ? (
                        <>
                          <div className="mt-1.5 font-mono text-2xl font-bold text-slate-200 tabular-nums">
                            {formatPtBrNumber(posicaoLowIlpnComparison.previous.belowMinCount)}
                            <span className="ml-1.5 text-xs font-medium text-slate-400">PLTs</span>
                          </div>
                          <div className="mt-1 font-mono text-[10.5px] text-slate-500 tabular-nums">
                            {posicaoLowIlpnComparison.previous.belowMinPct.toFixed(1).replace('.', ',')}% de{' '}
                            {formatPtBrNumber(posicaoLowIlpnComparison.previous.totalPlts)} PLTs
                          </div>
                        </>
                      ) : (
                        <div className="mt-2 font-mono text-xs text-slate-500">
                          {isLoadingPreviousReportDetail
                            ? 'Carregando...'
                            : previousReport
                              ? 'Sem índice PLT/ILPN no arquivo anterior'
                              : 'Nenhum relatório anterior encontrado'}
                        </div>
                      )}
                    </div>

                    {/* Data Atual */}
                    <div className="rounded-lg border border-white/[0.12] bg-[#151A25] px-3.5 py-3">
                      <div className="flex items-center justify-between gap-2 font-mono text-[10px] tracking-wider text-slate-300">
                        <span>DATA ATUAL</span>
                        <span className="text-cyan-300">
                          {posicaoLowIlpnComparison.current.dateLabel}
                        </span>
                      </div>
                      {posicaoLowIlpnComparison.current.hasPltIlpnData ? (
                        <>
                          <div className="mt-1.5 font-mono text-2xl font-bold text-white tabular-nums">
                            {formatPtBrNumber(posicaoLowIlpnComparison.current.belowMinCount)}
                            <span className="ml-1.5 text-xs font-medium text-slate-400">PLTs</span>
                          </div>
                          <div className="mt-1 font-mono text-[10.5px] text-slate-400 tabular-nums">
                            {posicaoLowIlpnComparison.current.belowMinPct.toFixed(1).replace('.', ',')}% de{' '}
                            {formatPtBrNumber(posicaoLowIlpnComparison.current.totalPlts)} PLTs
                          </div>
                        </>
                      ) : (
                        <div className="mt-2 font-mono text-xs text-slate-500">
                          {isLoadingReportDetail
                            ? 'Carregando base PLT/ILPN...'
                            : 'Sem índice PLT/ILPN'}
                        </div>
                      )}
                    </div>

                    {/* Variação */}
                    <div
                      className={`rounded-lg border px-3.5 py-3 ${
                        posicaoLowIlpnComparison.trend === 'positive'
                          ? 'border-emerald-400/30 bg-emerald-500/[0.08]'
                          : posicaoLowIlpnComparison.trend === 'negative'
                            ? 'border-rose-400/30 bg-rose-500/[0.08]'
                            : 'border-white/[0.08] bg-[#131720]'
                      }`}
                    >
                      <div className="font-mono text-[10px] tracking-wider text-slate-400">
                        VARIAÇÃO (DIAS)
                      </div>
                      {posicaoLowIlpnComparison.delta !== null ? (
                        <>
                          <div
                            className={`mt-1.5 flex items-baseline gap-1.5 font-mono text-2xl font-bold tabular-nums ${
                              posicaoLowIlpnComparison.trend === 'positive'
                                ? 'text-emerald-300'
                                : posicaoLowIlpnComparison.trend === 'negative'
                                  ? 'text-rose-300'
                                  : 'text-slate-200'
                            }`}
                          >
                            <span>
                              {posicaoLowIlpnComparison.delta > 0
                                ? `+${formatPtBrNumber(posicaoLowIlpnComparison.delta)}`
                                : posicaoLowIlpnComparison.delta < 0
                                  ? `−${formatPtBrNumber(Math.abs(posicaoLowIlpnComparison.delta))}`
                                  : '0'}
                            </span>
                            {posicaoLowIlpnComparison.deltaPct !== null && (
                              <span className="text-xs font-semibold">
                                ({posicaoLowIlpnComparison.delta > 0 ? '+' : ''}
                                {posicaoLowIlpnComparison.deltaPct.toFixed(1).replace('.', ',')}%)
                              </span>
                            )}
                          </div>
                          <div
                            className={`mt-1 font-mono text-[10.5px] font-medium ${
                              posicaoLowIlpnComparison.trend === 'positive'
                                ? 'text-emerald-300/90'
                                : posicaoLowIlpnComparison.trend === 'negative'
                                  ? 'text-rose-300/90'
                                  : 'text-slate-400'
                            }`}
                          >
                            {posicaoLowIlpnComparison.trend === 'positive'
                              ? 'Positivo · Menos PLTs < 16 ILPN'
                              : posicaoLowIlpnComparison.trend === 'negative'
                                ? 'Negativo · Mais PLTs < 16 ILPN'
                                : 'Estável · Mesmo volume'}
                          </div>
                        </>
                      ) : (
                        <div className="mt-2 font-mono text-xs text-slate-500">
                          Aguardando base do dia anterior
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Movimentação entre dias */}
                  {posicaoLowIlpnComparison.trend !== 'unavailable' && (
                    <div className="grid grid-cols-3 gap-2 rounded-lg border border-white/[0.06] bg-white/[0.02] px-3 py-2 font-mono text-[11px]">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-slate-400">Regularizados</span>
                        <span className="font-semibold text-emerald-300 tabular-nums">
                          {formatPtBrNumber(posicaoLowIlpnComparison.regularizedFromPrevCount)}
                        </span>
                      </div>
                      <div className="flex items-center justify-between gap-2 border-x border-white/[0.06] px-2.5">
                        <span className="text-slate-400">Permanecem &lt; {MIN_ILPN_PER_PLT}</span>
                        <span className="font-semibold text-amber-300 tabular-nums">
                          {formatPtBrNumber(posicaoLowIlpnComparison.persistedBelowCount)}
                        </span>
                      </div>
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-slate-400">Novos &lt; {MIN_ILPN_PER_PLT}</span>
                        <span className="font-semibold text-rose-300 tabular-nums">
                          {formatPtBrNumber(posicaoLowIlpnComparison.newBelowCount)}
                        </span>
                      </div>
                    </div>
                  )}

                  {/* Lista dos PLTs < 16 ILPN do dia atual */}
                  {posicaoLowIlpnComparison.current.hasPltIlpnData && (
                    <div className="border-t border-white/[0.08] pt-3">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <button
                          type="button"
                          onClick={() => setShowLowIlpnTable((v) => !v)}
                          className="inline-flex items-center gap-1.5 font-mono text-[10.5px] font-semibold tracking-wider text-slate-300 hover:text-white"
                        >
                          {showLowIlpnTable ? (
                            <ChevronUp className="h-3.5 w-3.5 text-slate-400" />
                          ) : (
                            <ChevronDown className="h-3.5 w-3.5 text-slate-400" />
                          )}
                          <span>
                            PLTs ABAIXO DE {MIN_ILPN_PER_PLT} ILPN (
                            {formatPtBrNumber(filteredLowIlpnPlts.length)})
                          </span>
                        </button>

                        {showLowIlpnTable && posicaoLowIlpnComparison.current.belowMinPlts.length > 0 && (
                          <div className="relative">
                            <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3 w-3 -translate-y-1/2 text-slate-500" />
                            <input
                              type="text"
                              value={lowIlpnSearch}
                              onChange={(e) => {
                                setLowIlpnSearch(e.target.value);
                                setShowAllLowIlpnRows(false);
                              }}
                              placeholder="Filtrar PLT, posição ou rua..."
                              className="h-7 w-52 rounded-md border border-white/10 bg-[#141822] pl-7 pr-2.5 font-mono text-[11px] text-slate-200 placeholder:text-slate-500 focus:border-cyan-400/40 focus:outline-none"
                            />
                          </div>
                        )}
                      </div>

                      {showLowIlpnTable && (
                        <div className="mt-2.5 overflow-x-auto">
                          {filteredLowIlpnPlts.length === 0 ? (
                            <p className="py-2 font-mono text-xs text-slate-500">
                              {posicaoLowIlpnComparison.current.belowMinPlts.length === 0
                                ? `Todos os PLTs estão com ${MIN_ILPN_PER_PLT} ou mais ILPNs.`
                                : 'Nenhum PLT encontrado para o filtro digitado.'}
                            </p>
                          ) : (
                            <>
                              <table className="w-full border-collapse text-left text-xs">
                                <thead>
                                  <tr className="border-b border-white/10 font-mono text-[10.5px] text-slate-400">
                                    <th className="py-1.5 pr-2 font-medium">PLT</th>
                                    <th className="py-1.5 px-2 font-medium">Posição</th>
                                    <th className="py-1.5 px-2 text-center font-medium">RUA</th>
                                    <th className="py-1.5 px-2 text-right font-medium">ILPNs</th>
                                    <th className="py-1.5 px-2 text-right font-medium">Faltam</th>
                                    {posicaoLowIlpnComparison.previous?.hasPltIlpnData && (
                                      <th className="py-1.5 px-2 text-right font-medium">Anterior</th>
                                    )}
                                    <th className="py-1.5 pl-2 text-right font-medium">Qtd</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-white/[0.05]">
                                  {(showAllLowIlpnRows
                                    ? filteredLowIlpnPlts
                                    : filteredLowIlpnPlts.slice(0, 15)
                                  ).map((item) => {
                                    const prevCount =
                                      posicaoLowIlpnComparison.previous?.hasPltIlpnData
                                        ? posicaoLowIlpnComparison.previous.allPltIlpnCounts.get(
                                            item.plt
                                          )
                                        : undefined;
                                    return (
                                      <tr key={item.plt} className="hover:bg-white/[0.03]">
                                        <td className="py-1.5 pr-2 font-mono font-semibold text-white">
                                          {item.plt}
                                        </td>
                                        <td className="py-1.5 px-2 font-mono text-slate-300">
                                          {item.primaryPosition}
                                          {item.positions.length > 1 && (
                                            <span className="ml-1 text-[10px] text-slate-500">
                                              +{item.positions.length - 1}
                                            </span>
                                          )}
                                        </td>
                                        <td className="py-1.5 px-2 text-center font-mono text-slate-400">
                                          {item.primaryRua}
                                        </td>
                                        <td className="py-1.5 px-2 text-right font-mono font-bold text-rose-300 tabular-nums">
                                          {item.ilpnCount}
                                        </td>
                                        <td className="py-1.5 px-2 text-right font-mono text-amber-300 tabular-nums">
                                          {item.missingToMin}
                                        </td>
                                        {posicaoLowIlpnComparison.previous?.hasPltIlpnData && (
                                          <td className="py-1.5 px-2 text-right font-mono tabular-nums">
                                            {prevCount !== undefined ? (
                                              <span className="text-slate-300">{prevCount}</span>
                                            ) : (
                                              <span className="text-[10.5px] text-rose-300">Novo</span>
                                            )}
                                          </td>
                                        )}
                                        <td className="py-1.5 pl-2 text-right font-mono text-cyan-300 tabular-nums">
                                          {formatQty(item.qtyL)}
                                        </td>
                                      </tr>
                                    );
                                  })}
                                </tbody>
                              </table>
                              {filteredLowIlpnPlts.length > 15 && (
                                <div className="mt-2 flex items-center justify-between font-mono text-[10.5px] text-slate-400">
                                  <span>
                                    Exibindo{' '}
                                    {showAllLowIlpnRows
                                      ? formatPtBrNumber(filteredLowIlpnPlts.length)
                                      : 15}{' '}
                                    de {formatPtBrNumber(filteredLowIlpnPlts.length)} PLTs
                                  </span>
                                  <button
                                    type="button"
                                    onClick={() => setShowAllLowIlpnRows((v) => !v)}
                                    className="text-cyan-300 hover:text-cyan-200 underline underline-offset-2"
                                  >
                                    {showAllLowIlpnRows ? 'Mostrar menos' : 'Ver todos'}
                                  </button>
                                </div>
                              )}
                            </>
                          )}
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}

              <div>
                <div className="mb-2 font-mono text-[10px] font-semibold tracking-wider text-slate-400">
                  VARIAÇÕES ENCONTRADAS
                </div>
                {(auditCategory.variations || []).length === 0 ? (
                  <p className="text-xs text-slate-500">
                    Nenhum registro encontrado para esta FASE nos filtros atuais.
                  </p>
                ) : (
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-white/10 text-slate-400">
                        <th className="py-2 pr-3 font-medium">Posição</th>
                        <th className="py-2 px-3 text-right font-medium">Linhas</th>
                        <th className="py-2 px-3 text-right font-medium">
                          {analytics?.headers?.colL || 'Coluna L'}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {analytics?.headers?.colM || 'Coluna M'}
                        </th>
                        <th className="py-2 pl-3 text-right font-medium">
                          {analytics?.headers?.colN || 'Diferença'}
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/[0.06]">
                      {(auditCategory.variations || []).map((v) => (
                        <tr key={v.rawPosition} className="hover:bg-white/[0.04]">
                          <td className="py-2 pr-3 font-mono font-medium text-white">
                            {v.rawPosition}
                          </td>
                          <td className="py-2 px-3 text-right font-mono text-slate-400 tabular-nums">
                            {formatPtBrNumber(v?.rowCount ?? 0)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono font-semibold text-cyan-300 tabular-nums">
                            {formatQty(v?.totalL ?? 0)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono text-violet-300 tabular-nums">
                            {formatQty(v?.totalM ?? 0)}
                          </td>
                          <td
                            className={`py-2 pl-3 text-right font-mono font-bold tabular-nums ${
                              (v?.diff ?? 0) < -0.0001 ? 'text-red-300' : 'text-emerald-300'
                            }`}
                          >
                            {formatDiffQty(v?.diff ?? 0)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>

              {(auditCategory.rows || []).length > 0 && (
                <div>
                  <div className="mb-2 font-mono text-[10px] font-semibold tracking-wider text-slate-400">
                    LINHAS DO RELATÓRIO ({formatPtBrNumber((auditCategory.rows || []).length)})
                  </div>
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-white/10 text-slate-400">
                        <th className="py-2 pr-3 font-medium">Linha</th>
                        <th className="py-2 px-3 font-medium">Posição</th>
                        <th className="py-2 px-3 text-right font-medium">
                          {analytics?.headers?.colL || 'Coluna L'}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {analytics?.headers?.colM || 'Coluna M'}
                        </th>
                        <th className="py-2 pl-3 text-right font-medium">
                          {analytics?.headers?.colN || 'Diferença'}
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/[0.06]">
                      {(auditCategory.rows || []).slice(0, 250).map((row, idx) => (
                        <tr key={`${row.rowNumber}-${idx}`} className="hover:bg-white/[0.04]">
                          <td className="py-1.5 pr-3 font-mono text-slate-500 tabular-nums">
                            #{row.rowNumber}
                          </td>
                          <td className="py-1.5 px-3 font-mono text-slate-200">
                            {row.rawPosition}
                          </td>
                          <td className="py-1.5 px-3 text-right font-mono text-white tabular-nums">
                            {formatQty(row?.qtyL ?? 0)}
                          </td>
                          <td className="py-1.5 px-3 text-right font-mono text-slate-300 tabular-nums">
                            {formatQty(row?.qtyM ?? 0)}
                          </td>
                          <td
                            className={`py-1.5 pl-3 text-right font-mono font-semibold tabular-nums ${
                              (row?.diff ?? 0) < -0.0001 ? 'text-red-300' : 'text-emerald-300'
                            }`}
                          >
                            {formatDiffQty(row?.diff ?? 0)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {(auditCategory.rows || []).length > 250 && (
                    <p className="mt-3 text-center font-mono text-[11px] text-slate-500">
                      Exibindo as primeiras 250 linhas de {formatPtBrNumber((auditCategory.rows || []).length)}.
                    </p>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Mapping Viewer Modal */}
      {mappingModalOpen && mapping && (
        <MappingViewerModal
          mapping={mapping}
          search={mappingSearch}
          onSearchChange={setMappingSearch}
          catFilter={mappingCatFilter}
          onCatFilterChange={setMappingCatFilter}
          filteredRules={filteredMappingRules}
          categoryCounts={mappingCategoryCounts}
          readOnly={readOnly}
          onUploadNew={() => {
            setMappingModalOpen(false);
            onRequestUploadMapping();
          }}
          onClose={() => setMappingModalOpen(false)}
          accentHex={accentHex}
        />
      )}
      {/* Full-Screen Breakdown Modal when Clicking Any Alert Tier */}
      {modalTierKey &&
        analytics?.deadlineTiers &&
        typeof document !== 'undefined' &&
        (() => {
          const tierKey = modalTierKey;
          const meta = TIME_ALERT_TIER_META[tierKey];
          const TierIcon =
            tierKey === 'decision_48h'
              ? Clock
              : tierKey === 'critical_7d'
                ? AlertTriangle
                : ShieldAlert;
          const tierStats =
            tierKey === 'decision_48h'
              ? analytics.deadlineTiers?.decision48h
              : tierKey === 'critical_7d'
                ? analytics.deadlineTiers?.critical7d
                : analytics.deadlineTiers?.adjustableOver7d;
          if (!tierStats || !meta) return null;
          const tierCategories = tierStats.categories || [];
          const tierPositions = tierStats.positions || [];

          const normQ = normalizePlainText(tierModalSearch);
          const filteredPositions = tierPositions.filter((pos) => {
            if (tierModalPhaseFilter !== 'ALL' && pos.category !== tierModalPhaseFilter) {
              return false;
            }
            if (!normQ) return true;
            return (
              normalizePlainText(pos.rawPosition).includes(normQ) ||
              normalizePlainText(pos.category).includes(normQ)
            );
          });

          const isTierFilteredOnDashboard = selectedTier === tierKey;

          return createPortal(
            <div
              role="dialog"
              aria-modal="true"
              aria-label={`Posições em ${meta.title} — ${meta.tag}`}
              className="fixed inset-0 z-50 flex flex-col bg-[#070A11]/97 text-slate-100 backdrop-blur-2xl"
            >
              {/* Top Bar */}
              <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/[0.08] px-6 py-4 shrink-0">
                <div className="flex items-center gap-3 min-w-0">
                  <div
                    className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-xl border ${meta.borderClass} ${meta.bgClass} ${meta.textClass}`}
                  >
                    <TierIcon className="h-5 w-5" />
                  </div>
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-2">
                      <h2 className="text-base font-bold tracking-tight text-white sm:text-lg">
                        {meta.title} · {meta.tag}
                      </h2>
                    </div>
                    <p className="text-xs text-slate-400 tabular-nums">
                      {tierCategories.length}{' '}
                      {tierCategories.length === 1 ? 'grupo' : 'grupos'} ·{' '}
                      {tierPositions.length}{' '}
                      {tierPositions.length === 1 ? 'posição' : 'posições'}
                    </p>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2.5">
                  <div className="relative flex items-center">
                    <Search className="pointer-events-none absolute left-3 h-3.5 w-3.5 text-slate-500" />
                    <input
                      type="text"
                      value={tierModalSearch}
                      onChange={(e) => setTierModalSearch(e.target.value)}
                      placeholder="Buscar posição ou grupo..."
                      className="h-9 w-56 rounded-lg border border-white/[0.1] bg-white/[0.04] pl-8 pr-8 text-xs text-white placeholder:text-slate-500 focus:border-white/25 focus:outline-none sm:w-64"
                    />
                    {tierModalSearch && (
                      <button
                        type="button"
                        onClick={() => setTierModalSearch('')}
                        aria-label="Limpar busca"
                        className="absolute right-2.5 text-slate-400 hover:text-white"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>

                  <button
                    type="button"
                    onClick={() =>
                      setSelectedTier((prev) => (prev === tierKey ? 'ALL' : tierKey))
                    }
                    className={`inline-flex h-9 items-center gap-2 rounded-lg border px-3.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                      isTierFilteredOnDashboard
                        ? `${meta.activeBorderClass} ${meta.textClass}`
                        : 'border-white/15 bg-white/[0.05] text-slate-200 hover:bg-white/[0.1]'
                    }`}
                  >
                    {isTierFilteredOnDashboard ? 'Filtro ativo no painel (Limpar)' : 'Filtrar painel por este prazo'}
                  </button>

                  <button
                    type="button"
                    onClick={() => setModalTierKey(null)}
                    aria-label="Fechar tela de posições"
                    className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-white/15 bg-white/[0.05] px-3.5 text-xs font-medium text-slate-200 transition-colors hover:bg-white/[0.12] hover:text-white whitespace-nowrap shrink-0"
                  >
                    <X className="h-4 w-4" />
                    <span>Fechar</span>
                  </button>
                </div>
              </div>

              {/* Summary KPIs + Groups Strip */}
              <div className="border-b border-white/[0.07] bg-white/[0.015] px-6 py-4 space-y-4 shrink-0">
                <div className="grid grid-cols-2 gap-4 sm:grid-cols-4">
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      {analytics?.headers?.colN || 'Diferença'}
                    </div>
                    <div className="mt-0.5 font-mono text-xl font-bold text-white tabular-nums sm:text-2xl">
                      {formatQty(tierStats.diff ?? 0)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      {analytics?.headers?.colL || 'Coluna L'}
                    </div>
                    <div className="mt-0.5 font-mono text-xl font-bold text-slate-200 tabular-nums sm:text-2xl">
                      {formatQty(tierStats.totalL ?? 0)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      {analytics?.headers?.colM || 'Coluna M'}
                    </div>
                    <div className="mt-0.5 font-mono text-xl font-bold text-slate-200 tabular-nums sm:text-2xl">
                      {formatQty(tierStats.totalM ?? 0)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      Participação no total
                    </div>
                    <div className={`mt-0.5 font-mono text-xl font-bold tabular-nums sm:text-2xl ${meta.textClass}`}>
                      {(tierStats.shareL ?? 0).toLocaleString('pt-BR', {
                        minimumFractionDigits: 1,
                        maximumFractionDigits: 1,
                      })}
                      %
                    </div>
                  </div>
                </div>

                {tierCategories.length > 0 && (
                  <div className="space-y-2">
                    <div className="flex items-center justify-between text-[11px] font-medium text-slate-400">
                      <span>Grupos neste prazo</span>
                      {tierModalPhaseFilter !== 'ALL' && (
                        <button
                          type="button"
                          onClick={() => setTierModalPhaseFilter('ALL')}
                          className="text-xs text-slate-300 hover:text-white underline underline-offset-2"
                        >
                          Mostrar todos os grupos
                        </button>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {tierCategories.map((cat) => {
                        const activeGroup = tierModalPhaseFilter === cat.category;
                        return (
                          <button
                            key={cat.category}
                            type="button"
                            onClick={() =>
                              setTierModalPhaseFilter((prev) =>
                                prev === cat.category ? 'ALL' : cat.category
                              )
                            }
                            className={`flex items-center gap-2.5 rounded-lg border px-3 py-1.5 text-left transition-colors ${
                              activeGroup
                                ? 'border-white/35 bg-white/[0.12] text-white'
                                : 'border-white/[0.08] bg-white/[0.03] text-slate-300 hover:bg-white/[0.07] hover:text-white'
                            }`}
                          >
                            <span
                              className="h-2.5 w-2.5 rounded-sm shrink-0"
                              style={{ backgroundColor: cat.color }}
                            />
                            <span className="text-xs font-medium">{cat.category}</span>
                            <span className="font-mono text-xs font-semibold text-white tabular-nums">
                              {formatQty(cat?.diff ?? 0)}
                            </span>
                            <span className="font-mono text-[10.5px] text-slate-400 tabular-nums">
                              {(cat?.shareL ?? 0).toLocaleString('pt-BR', {
                                minimumFractionDigits: 1,
                                maximumFractionDigits: 1,
                              })}
                              %
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>

              {/* Full-Screen Positions Table */}
              <div className="flex-1 min-h-0 overflow-y-auto px-6 py-4">
                {filteredPositions.length === 0 ? (
                  <div className="flex h-full min-h-[200px] items-center justify-center text-sm text-slate-500">
                    Nenhuma posição encontrada para este filtro.
                  </div>
                ) : (
                  <table className="w-full border-collapse text-left text-xs sm:text-[13px]">
                    <thead className="sticky top-0 z-10 bg-[#070A11] border-b border-white/10 text-slate-400">
                      <tr>
                        <th className="py-3 pr-4 font-medium">Posição</th>
                        <th className="py-3 px-4 font-medium">Grupo</th>
                        <th className="py-3 px-4 text-right font-medium">Linhas</th>
                        <th className="py-3 px-4 text-right font-medium">
                          {analytics?.headers?.colN || 'Diferença'}
                        </th>
                        <th className="py-3 px-4 text-right font-medium">
                          {analytics?.headers?.colL || 'Coluna L'}
                        </th>
                        <th className="py-3 px-4 text-right font-medium">
                          {analytics?.headers?.colM || 'Coluna M'}
                        </th>
                        <th className="py-3 pl-4 text-right font-medium">% no prazo</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/[0.06]">
                      {filteredPositions.map((pos) => (
                        <tr
                          key={`${pos.category}__${pos.rawPosition}`}
                          className="transition-colors hover:bg-white/[0.04]"
                        >
                          <td className="py-2.5 pr-4 font-mono font-semibold text-white">
                            {pos.rawPosition}
                          </td>
                          <td className="py-2.5 px-4">
                            <span className="inline-flex items-center gap-2 text-slate-300">
                              <span
                                className="h-2 w-2 rounded-sm shrink-0"
                                style={{ backgroundColor: pos.color }}
                              />
                              <span>{pos.category}</span>
                            </span>
                          </td>
                          <td className="py-2.5 px-4 text-right font-mono text-slate-400 tabular-nums">
                            {formatPtBrNumber(pos?.rowCount ?? 0)}
                          </td>
                          <td className="py-2.5 px-4 text-right font-mono font-semibold text-white tabular-nums">
                            {formatQty(pos?.diff ?? 0)}
                          </td>
                          <td className="py-2.5 px-4 text-right font-mono text-slate-300 tabular-nums">
                            {formatQty(pos?.totalL ?? 0)}
                          </td>
                          <td className="py-2.5 px-4 text-right font-mono text-slate-400 tabular-nums">
                            {formatQty(pos?.totalM ?? 0)}
                          </td>
                          <td className="py-2.5 pl-4 text-right font-mono text-slate-400 tabular-nums">
                            {(pos?.shareL ?? 0).toLocaleString('pt-BR', {
                              minimumFractionDigits: 1,
                              maximumFractionDigits: 1,
                            })}
                            %
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>,
            document.body
          );
        })()}
    </div>
  );
};

interface MappingViewerModalProps {
  mapping: GeneralStockMappingConfig;
  search: string;
  onSearchChange: (v: string) => void;
  catFilter: string;
  onCatFilterChange: (v: string) => void;
  filteredRules: GeneralStockMappingConfig['rules'];
  categoryCounts: Map<string, number>;
  readOnly: boolean;
  onUploadNew: () => void;
  onClose: () => void;
  accentHex: string;
}

const MappingViewerModal: React.FC<MappingViewerModalProps> = ({
  mapping,
  search,
  onSearchChange,
  catFilter,
  onCatFilterChange,
  filteredRules,
  categoryCounts,
  readOnly,
  onUploadNew,
  onClose,
  accentHex,
}) => {
  const modalUid = useId();
  return (
  <div
    className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm"
    onClick={onClose}
  >
    <div
      className="glow-card flex max-h-[85vh] w-full max-w-3xl flex-col rounded-2xl border border-white/15 bg-[#101217] p-6 text-slate-100 shadow-2xl"
      onClick={(e) => e.stopPropagation()}
    >
      <div className="flex items-start justify-between gap-4 border-b border-white/[0.08] pb-4">
        <div>
          <h2 className="text-base font-bold text-white">Tabela De/Para Salva</h2>
          <p className="mt-1 flex items-center gap-2 text-xs text-slate-400">
            <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-400" />
            <span>
              {formatPtBrNumber(mapping.rules.length)} variações gravadas
            </span>
          </p>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="rounded-lg p-1.5 text-slate-400 hover:bg-white/10 hover:text-white"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      <div className="mt-4 flex flex-wrap items-center gap-2.5">
        <div className="relative flex-1 min-w-[200px]">
          <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
          <input
            id={`${modalUid}-mapping-search`}
            name="general-stock-mapping-search"
            aria-label="Buscar variação ou fase no De/Para"
            type="text"
            value={search}
            onChange={(e) => onSearchChange(e.target.value)}
            placeholder="Buscar variação ou FASE..."
            className="h-9 w-full rounded-full border border-white/15 bg-[#0B0D11]/90 pl-9 pr-4 text-xs text-slate-100 placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
          />
        </div>

        <select
          id={`${modalUid}-mapping-cat`}
          name="general-stock-mapping-cat"
          aria-label="Filtrar FASE do De/Para"
          value={catFilter}
          onChange={(e) => onCatFilterChange(e.target.value)}
          className="h-9 rounded-full border border-white/15 bg-[#0B0D11]/90 px-3.5 font-mono text-xs text-slate-200 focus:border-blue-500 focus:outline-none"
        >
          <option value="ALL">Todas as Fases ({mapping.rules.length})</option>
          {GENERAL_STOCK_CATEGORIES.map((cat) => (
            <option key={cat} value={cat}>
              {cat} ({categoryCounts.get(cat) || 0})
            </option>
          ))}
        </select>
      </div>

      <div className="mt-4 flex-1 overflow-auto rounded-xl border border-white/[0.08] bg-[#0B0D11]/60">
        <table className="w-full border-collapse text-left text-xs">
          <thead className="sticky top-0 bg-[#0B0D11]">
            <tr className="border-b border-white/10 font-mono text-[10px] tracking-wider text-slate-400">
              <th className="py-2.5 px-4 font-medium">ENDEREÇO / VARIAÇÃO</th>
              <th className="py-2.5 px-4 font-medium">FASE</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-white/[0.05]">
            {filteredRules.slice(0, 400).map((rule) => (
              <tr key={rule.normalizedKey} className="hover:bg-white/[0.03]">
                <td className="py-2 px-4 font-mono text-slate-200">{rule.variation}</td>
                <td className="py-2 px-4">
                  <span className="inline-flex items-center gap-2 font-mono text-xs font-semibold text-white">
                    <span
                      className="h-2 w-2 rounded-full shrink-0"
                      style={{ backgroundColor: GENERAL_STOCK_CATEGORY_COLORS[rule.category] }}
                    />
                    {rule.category}
                  </span>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {filteredRules.length > 400 && (
          <p className="py-3 text-center font-mono text-[11px] text-slate-500">
            Exibindo 400 de {formatPtBrNumber(filteredRules.length)} regras. Use a busca acima para
            filtrar.
          </p>
        )}
      </div>

      <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-white/[0.08] pt-4">
        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={() => exportGeneralStockMappingToExcel(mapping, filteredRules)}
            className="inline-flex items-center gap-2 rounded-full border border-emerald-400/30 bg-emerald-500/15 px-4 py-2 font-mono text-xs font-semibold text-emerald-200 transition-colors hover:bg-emerald-500/25 hover:text-white"
          >
            <Download className="h-3.5 w-3.5" />
            {filteredRules.length !== mapping.rules.length
              ? `Exportar De/Para filtrado (${formatPtBrNumber(filteredRules.length)})`
              : `Exportar De/Para (.xlsx)`}
          </button>
          {!readOnly && (
            <button
              type="button"
              onClick={onUploadNew}
              className="inline-flex items-center gap-2 rounded-full px-4 py-2 font-mono text-xs font-semibold text-white transition-opacity hover:opacity-90"
              style={{ backgroundColor: accentHex }}
            >
              <Upload className="h-3.5 w-3.5" />
              Substituir Arquivo De/Para
            </button>
          )}
        </div>
        <button
          type="button"
          onClick={onClose}
          className="rounded-full border border-white/15 px-4 py-2 text-xs font-medium text-slate-300 hover:bg-white/10"
        >
          Fechar
        </button>
      </div>
    </div>
  </div>
  );
};
