import React, { useEffect, useId, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  ArrowRight,
  ChevronDown,
  ChevronRight,
  Clock,
  Download,
  Eye,
  Search,
  Settings2,
  ShieldAlert,
  Trophy,
  Upload,
  User,
  Users,
  X,
} from 'lucide-react';
import {
  exportPickingAlertToExcel,
  extractRuaFromPosition,
  resolvePickingRua,
  type PickingAlertExportDateSummary,
  type PickingAlertExportDetailRow,
  type PickingAlertExportLocalSummary,
} from '../utils/pickingAlertExcelExport';
import {
  computePickingUserRanking,
  exportPickingUserRankingToExcel,
} from '../utils/pickingUserRankingExcelExport';
import type {
  C1KardexFileRecord,
  CriteriaConfig,
  GeneralStockFileRecord,
  GlobalFilterState,
  ParsedSheetData,
  SavedSnapshot,
  SheetC1HistoryIndex,
  SheetColumnInfo,
  TransientExtractionResult,
  TransientFamily,
  TransientRecord,
} from '../types/warehouse';
import {
  classifyRecebimentoPosition,
  classifyTransientPosition,
  detectIlpnAndPltColumns,
  formatPtBrNumber,
  isC1Position,
  normalizeIlpnCode,
  normalizePltCode,
  parseFlexibleDate,
  parseFlexibleNumber,
} from '../utils/excelParser';
import { getReportDefaultIsoDate } from '../utils/generalStockEngine';
import {
  buildBaseRecordsByOriginDate,
  computeOverviewReconciledStats,
  extractSnapshotFiltered,
  formatSnapShortDate,
  resolveComparisonSnapshots,
  type CompareScope,
} from '../utils/inventoryComparison';
import { getLocationColor } from '../utils/locationColors';
import {
  formatIsoDatePtBr,
  getBaselineCutoffDateKey,
  getGeneralStockReportDateKey,
  getSnapshotFinalDateKey,
  getSnapshotReportDateKey,
} from '../utils/snapshotStorage';
import {
  ACTIVE_TIME_ALERT_ORDER,
  TIME_ALERT_TIER_META,
  classifyCalendarDateTier,
  type ActiveTimeAlertTier,
} from '../utils/timeAlertTiers';
import { DateMultiPicker, type AvailableDateOption } from './DateMultiPicker';
import {
  StackedTrendChart,
  type StackedDateBucket,
  type StackedLocationSeries,
} from './StackedTrendChart';

interface OverviewDashboardProps {
  extraction: TransientExtractionResult;
  criteria: CriteriaConfig;
  columns: SheetColumnInfo[];
  snapshots?: SavedSnapshot[];
  baselineSnapshotId?: string;
  afterSnapshotId?: string;
  globalFilter?: GlobalFilterState;
  moduleKind?: 'picking' | 'recebimento' | 'expedicao';
  onUpdateSectorCriteria?: (next: CriteriaConfig) => void;
  readOnly?: boolean;
  onRequestUpload?: () => void;
  onOpenDetailedHistory?: () => void;
  accentHex?: string;
  accentSoftHex?: string;
  generalStockFiles?: GeneralStockFileRecord[];
  c1KardexFiles?: C1KardexFileRecord[];
  onEnsureGeneralDetail?: (report: GeneralStockFileRecord) => Promise<unknown>;
}

interface LocationCardItem {
  code: string;
  family: TransientFamily;
  color: string;
  totalQty: number;
  series: number[];
  records: TransientRecord[];
}

const FAMILIES: TransientFamily[] = ['PICSHORT', 'SUBIDA', 'RUA'];

const FAMILY_COLORS: Record<TransientFamily, string> = {
  PICSHORT: '#22B8CF',
  SUBIDA: '#F59E0B',
  RUA: '#A78BFA',
  SORTER: '#22B8CF',
};

function buildStepSparklinePath(values: number[], width: number, height: number): string {
  if (values.length === 0) return '';
  if (values.length === 1) {
    const y = height - 4;
    return `M 0 ${y} L ${width} ${y}`;
  }

  const min = Math.min(...values);
  const max = Math.max(...values);
  const span = max - min;
  const padY = 4;
  const usableH = height - padY * 2;

  const getY = (v: number) => {
    if (span === 0) return height - padY - usableH * 0.25;
    return height - padY - ((v - min) / span) * usableH;
  };

  const stepX = width / (values.length - 1);
  let d = `M 0 ${getY(values[0] ?? 0)}`;
  for (let i = 1; i < values.length; i++) {
    const x = i * stepX;
    const prevY = getY(values[i - 1] ?? 0);
    const nextY = getY(values[i] ?? 0);
    d += ` L ${x} ${prevY} L ${x} ${nextY}`;
  }
  return d;
}

function getShortDayLabel(label: string): string {
  const m = label.match(/^(\d{2}\/\d{2})(?:\/\d{2,4})?$/);
  return m?.[1] ?? label.slice(0, 8);
}

function getIsoWeekInfo(year: number, month: number, day: number): { isoYear: number; week: number } {
  const d = new Date(Date.UTC(year, month - 1, day));
  const dayNum = d.getUTCDay() || 7; // Mon=1 .. Sun=7
  d.setUTCDate(d.getUTCDate() + 4 - dayNum); // Thursday determines ISO week year & number
  const isoYear = d.getUTCFullYear();
  const yearStart = new Date(Date.UTC(isoYear, 0, 1));
  const week = Math.ceil(((d.getTime() - yearStart.getTime()) / 86400000 + 1) / 7);
  return { isoYear, week };
}

function getWeekBucketKeyAndLabel(
  dateKey: string,
  dateLabel: string
): { key: string; label: string; shortLabel: string } {
  const iso = dateKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!iso) return { key: dateKey, label: dateLabel, shortLabel: dateLabel };

  const y = Number(iso[1]);
  const m = Number(iso[2]);
  const dayVal = Number(iso[3]);
  const { isoYear, week } = getIsoWeekInfo(y, m, dayVal);
  const weekPad = String(week).padStart(2, '0');

  const d = new Date(Date.UTC(y, m - 1, dayVal));
  const dayNum = d.getUTCDay() || 7;
  const monday = new Date(d);
  monday.setUTCDate(d.getUTCDate() - (dayNum - 1));
  const sunday = new Date(monday);
  sunday.setUTCDate(monday.getUTCDate() + 6);

  const md = String(monday.getUTCDate()).padStart(2, '0');
  const mm = String(monday.getUTCMonth() + 1).padStart(2, '0');
  const sd = String(sunday.getUTCDate()).padStart(2, '0');
  const sm = String(sunday.getUTCMonth() + 1).padStart(2, '0');

  return {
    key: `${isoYear}-W${weekPad}`,
    shortLabel: `Sem ${weekPad}`,
    label: `Semana ${weekPad} (${md}/${mm}–${sd}/${sm})`,
  };
}

const DEFAULT_FILTER: GlobalFilterState = {
  selectedDateKeys: [],
  position: 'ALL',
};

export const OverviewDashboard: React.FC<OverviewDashboardProps> = ({
  extraction,
  criteria,
  columns,
  snapshots = [],
  baselineSnapshotId = '',
  afterSnapshotId = '',
  globalFilter = DEFAULT_FILTER,
  moduleKind = 'picking',
  onUpdateSectorCriteria,
  readOnly = false,
  onRequestUpload,
  onOpenDetailedHistory,
  accentHex = '#3B82F6',
  accentSoftHex = '#60A5FA',
  generalStockFiles = [],
  c1KardexFiles = [],
  onEnsureGeneralDetail,
}) => {
  const uid = useId();
  const [highlightedCode, setHighlightedCode] = useState<string | null>(null);
  const [selectedTier, setSelectedTier] = useState<'ALL' | ActiveTimeAlertTier>('ALL');
  const [auditLocation, setAuditLocation] = useState<LocationCardItem | null>(null);
  const [auditDateFilter, setAuditDateFilter] = useState<string>('ALL');
  const [auditUserFilter, setAuditUserFilter] = useState<string>('ALL');
  const [auditSearch, setAuditSearch] = useState<string>('');
  const [expandedAuditUsers, setExpandedAuditUsers] = useState<Record<string, boolean>>({});
  const [isExportingAuditExcel, setIsExportingAuditExcel] = useState(false);
  const [overviewUserLocationFilter, setOverviewUserLocationFilter] = useState<string>('ALL');
  const [overviewUserSearch, setOverviewUserSearch] = useState<string>('');
  const [expandedOverviewUsers, setExpandedOverviewUsers] = useState<Record<string, boolean>>({});
  const [isExportingUserRankExcel, setIsExportingUserRankExcel] = useState(false);
  const [compareScope, setCompareScope] = useState<CompareScope>('before_and_after');
  const resetKey = `${afterSnapshotId}::${snapshots.length}`;
  const [customAfterState, setCustomAfterState] = useState<{
    key: string;
    value: string | null;
  }>({ key: resetKey, value: null });
  const customAfterId = customAfterState.key === resetKey ? customAfterState.value : null;
  const [hoveredKpi, setHoveredKpi] = useState<'recovered' | 'added' | null>(null);
  const [showSectorColumns, setShowSectorColumns] = useState(false);
  const [modalTierKey, setModalTierKey] = useState<ActiveTimeAlertTier | null>(null);
  const [tierModalSearch, setTierModalSearch] = useState('');
  const [tierModalLocFilter, setTierModalLocFilter] = useState<string>('ALL');
  const [isExportingTierExcel, setIsExportingTierExcel] = useState(false);
  const [expandedPltKeys, setExpandedPltKeys] = useState<Record<string, boolean>>({});
  const attemptedGeneralDetailSigRef = useRef<string>('');

  const openTierModal = (tierKey: ActiveTimeAlertTier) => {
    setTierModalSearch('');
    setTierModalLocFilter('ALL');
    setExpandedPltKeys({});
    setModalTierKey(tierKey);
  };

  useEffect(() => {
    if (!modalTierKey && !auditLocation) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (modalTierKey) setModalTierKey(null);
        else if (auditLocation) setAuditLocation(null);
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [modalTierKey, auditLocation]);

  // Se o link compartilhado abriu diretamente nos Cards dos Prazos do Picking antes de abrir Estoque Geral,
  // hidrata o detalhe compacto (somente leitura) do Estoque Geral para cruzar ILPN (Coluna E) -> Commodities (G) / Depto (K).
  useEffect(() => {
    if ((!modalTierKey && !auditLocation) || !onEnsureGeneralDetail) return;
    if (!generalStockFiles || generalStockFiles.length === 0) return;
    const latestWithCloudDetail = [...generalStockFiles]
      .reverse()
      .find(
        (r) =>
          Boolean(r.cloudDetailMeta && r.cloudDetailMeta.chunkCount > 0) &&
          !r.pltIlpnPacked
      );
    if (!latestWithCloudDetail) return;
    const sig = `${latestWithCloudDetail.id}::${latestWithCloudDetail.cloudDetailMeta?.sig || ''}`;
    if (attemptedGeneralDetailSigRef.current === sig) return;
    attemptedGeneralDetailSigRef.current = sig;
    void onEnsureGeneralDetail(latestWithCloudDetail);
  }, [modalTierKey, auditLocation, generalStockFiles, onEnsureGeneralDetail]);

  const {
    orderedSnapshots,
    baselineSnap,
    effectiveAfterSnap,
    postBaselineSnapshots,
  } = useMemo(() => {
    const resolved = resolveComparisonSnapshots(
      snapshots,
      baselineSnapshotId,
      afterSnapshotId,
      customAfterId
    );
    // Nas abas PICKING e RECEBIMENTO > VISÃO GERAL, a foto operacional principal tem sempre como referência
    // o arquivo de data mais recente disponível (quando o usuário não selecionou manualmente outra data).
    if (
      (moduleKind === 'picking' || moduleKind === 'recebimento') &&
      !customAfterId &&
      resolved.orderedSnapshots.length > 0
    ) {
      const latestSnap =
        resolved.orderedSnapshots[resolved.orderedSnapshots.length - 1] ||
        resolved.effectiveAfterSnap;
      return {
        ...resolved,
        effectiveAfterSnap: latestSnap,
      };
    }
    return resolved;
  }, [snapshots, baselineSnapshotId, afterSnapshotId, customAfterId, moduleKind]);

  const cutoffDateKey = useMemo(
    () => getBaselineCutoffDateKey(baselineSnap),
    [baselineSnap]
  );

  const { baseRecords } = useMemo(
    () =>
      buildBaseRecordsByOriginDate(
        orderedSnapshots,
        baselineSnap?.id,
        cutoffDateKey,
        globalFilter,
        effectiveAfterSnap?.id
      ),
    [orderedSnapshots, baselineSnap?.id, cutoffDateKey, globalFilter, effectiveAfterSnap?.id]
  );

  const baselineOnlyExt = useMemo(
    () => extractSnapshotFiltered(baselineSnap, globalFilter),
    [baselineSnap, globalFilter]
  );

  const baselineOnlyRecords = useMemo(() => {
    const recs = baselineOnlyExt?.records || [];
    return recs.filter((r) => (r.isCalendarDate ? r.dateKey <= cutoffDateKey : true));
  }, [baselineOnlyExt, cutoffDateKey]);

  const afterExt = useMemo(
    () => extractSnapshotFiltered(effectiveAfterSnap, globalFilter),
    [effectiveAfterSnap, globalFilter]
  );

  const summaryStats = useMemo(
    () =>
      computeOverviewReconciledStats(
        compareScope,
        baselineOnlyRecords,
        baseRecords,
        afterExt?.records || [],
        cutoffDateKey
      ),
    [compareScope, baselineOnlyRecords, baseRecords, afterExt, cutoffDateKey]
  );

  const baseShort = formatSnapShortDate(baselineSnap);
  const currShort = formatSnapShortDate(effectiveAfterSnap);
  const isRecebimentoMode =
    moduleKind === 'recebimento' || criteria.positionMatchMode === 'recebimento';
  const isExpedicaoMode =
    moduleKind === 'expedicao' || criteria.positionMatchMode === 'all_positions';
  const isSectorMode = isRecebimentoMode || isExpedicaoMode;
  const sectorLabelUpper =
    moduleKind === 'recebimento'
      ? 'RECEBIMENTO'
      : moduleKind === 'expedicao'
        ? 'EXPEDIÇÃO'
        : 'SETOR';
  const cutoffShort = isExpedicaoMode
    ? formatIsoDatePtBr(cutoffDateKey).slice(0, 5) || baseShort
    : '13/11';

  const refDateOptions = useMemo<AvailableDateOption[]>(() => {
    return postBaselineSnapshots.map((s) => {
      const iso = getSnapshotFinalDateKey(s);
      const label = formatIsoDatePtBr(iso) || formatSnapShortDate(s);
      return {
        key: iso,
        label,
        sortValue: Number(iso.replace(/-/g, '')) || 0,
        isCalendarDate: /^\d{4}-\d{2}-\d{2}$/.test(iso),
      };
    });
  }, [postBaselineSnapshots]);

  const firstKpiScopeTag =
    compareScope === 'after_13'
      ? `(EM ${baseShort} · > ${cutoffShort})`
      : `(BASE ${baseShort})`;

  const pendingKpiScopeTag =
    compareScope === 'until_13'
      ? `(≤ ${cutoffShort} · ${currShort})`
      : compareScope === 'after_13'
        ? `(> ${cutoffShort} · ${currShort})`
        : `(${currShort})`;

  const activeExtraction =
    orderedSnapshots.length >= 2 && afterExt ? afterExt : extraction;

  const scopedActiveRecords = useMemo(() => {
    if (compareScope === 'before_and_after') return activeExtraction.records;
    if (compareScope === 'until_13') {
      return activeExtraction.records.filter((rec) =>
        rec.isCalendarDate ? rec.dateKey <= cutoffDateKey : true
      );
    }
    return activeExtraction.records.filter(
      (rec) => rec.isCalendarDate && rec.dateKey > cutoffDateKey
    );
  }, [activeExtraction.records, compareScope, cutoffDateKey]);

  const isPickingC1KardexEnabled =
    moduleKind === 'picking' || moduleKind === 'recebimento';

  // Índice Histórico C1- (somente leitura para consulta nos cards de alerta e modal de PRAZOS do PICKING):
  // Varre TODOS os arquivos carregados no sistema (todos os snapshots de PICKING, todos os relatórios
  // de ESTOQUE GERAL e o índice C1- persistido no IndexedDB local), ordenados da data mais recente
  // para a mais antiga (ex: 08/12 -> 07/12 -> 06/12 -> 05/12... até o mais antigo).
  // Armazena o histórico datado de cada ILPN/PLT em "C1-" para permitir corte exato pela data da Coluna S.
  const c1KardexData = useMemo(() => {
    interface C1PltOrigin {
      position: string;
      reportDateIso: string;
      reportDateLabel: string;
    }
    interface C1IlpnOrigin {
      position: string;
      reportDateIso: string;
      reportDateLabel: string;
      plt?: string;
    }
    interface KardexSourceItem {
      reportDateIso: string;
      reportDateLabel: string;
      uploadedAtIso: string;
      preIndexed?: SheetC1HistoryIndex;
      sheet?: ParsedSheetData;
      pltIlpnPacked?: string;
      allowTransientFallback?: boolean;
    }

    interface ExternalMetaSets {
      commodities: Set<string>;
      departments: Set<string>;
    }

    const normalizeToIsoDate = (raw?: string): string => {
      if (!raw) return '';
      const trimmed = raw.trim();
      const isoMatch = trimmed.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (isoMatch) return `${isoMatch[1]}-${isoMatch[2]}-${isoMatch[3]}`;
      const brMatch = trimmed.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/);
      if (brMatch) {
        const dd = brMatch[1].padStart(2, '0');
        const mm = brMatch[2].padStart(2, '0');
        const yyyy = brMatch[3].length === 2 ? `20${brMatch[3]}` : brMatch[3];
        return `${yyyy}-${mm}-${dd}`;
      }
      return '';
    };

    const isCleanMetaToken = (val: string | undefined | null): val is string => {
      if (!val) return false;
      const t = val.trim();
      if (!t) return false;
      const u = t.toUpperCase();
      return (
        t !== '-' &&
        t !== '—' &&
        t !== '–' &&
        u !== 'N/A' &&
        u !== 'NA' &&
        u !== 'NULL' &&
        u !== 'UNDEFINED'
      );
    };

    const splitCleanMetaTokens = (raw: string | undefined | null): string[] => {
      if (!isCleanMetaToken(raw)) return [];
      return raw
        .split(/\s*\/\s*|\n/)
        .map((s) => s.trim())
        .filter((s) => isCleanMetaToken(s));
    };

    const byPlt = new Map<string, C1PltOrigin[]>();
    const byIlpn = new Map<string, C1IlpnOrigin[]>();
    // Índice cruzado pela referência ILPN (Coluna E) e PLT (Coluna P) -> Commodities (Coluna G) e Departamento (Coluna K)
    const metaByIlpn = new Map<string, ExternalMetaSets>();
    const metaByPlt = new Map<string, ExternalMetaSets>();
    // Fallback somente leitura para exibir ILPNs caso o snapshot atual de PICKING tenha sido salvo antes da persistência de ILPNs
    const fallbackPltIlpnsByLocDate = new Map<string, Record<string, number>>();
    const fallbackPltIlpnsGlobal = new Map<string, Record<string, number>>();
    const fallbackLocDateIlpns = new Map<string, Record<string, { qty: number; plt?: string }>>();

    const ingestMetaForKey = (
      targetMap: Map<string, ExternalMetaSets>,
      rawCode: string | undefined | null,
      commTokens: string[],
      deptTokens: string[],
      allowNumericAlias = false
    ) => {
      if (!isCleanMetaToken(rawCode) || (commTokens.length === 0 && deptTokens.length === 0)) {
        return;
      }
      const upper = rawCode.trim().toUpperCase();
      const register = (key: string) => {
        let entry = targetMap.get(key);
        if (!entry) {
          entry = { commodities: new Set<string>(), departments: new Set<string>() };
          targetMap.set(key, entry);
        }
        for (const c of commTokens) entry.commodities.add(c);
        for (const d of deptTokens) entry.departments.add(d);
      };
      register(upper);
      if (allowNumericAlias && /^0+\d+$/.test(upper)) {
        const stripped = upper.replace(/^0+/, '');
        if (stripped && stripped !== upper) register(stripped);
      }
    };

    const lookupMetaByIlpnOrPlt = (
      ilpnCode?: string,
      pltCode?: string
    ): { commodities: string[]; departments: string[] } => {
      const commSet = new Set<string>();
      const deptSet = new Set<string>();

      const addFrom = (entry: ExternalMetaSets | undefined) => {
        if (!entry) return;
        for (const c of entry.commodities) commSet.add(c);
        for (const d of entry.departments) deptSet.add(d);
      };

      // Prioridade 1: referência direta pelo ILPN da Coluna E
      if (isCleanMetaToken(ilpnCode)) {
        const upper = ilpnCode.trim().toUpperCase();
        const exact = metaByIlpn.get(upper);
        if (exact) {
          addFrom(exact);
        } else if (/^0+\d+$/.test(upper)) {
          addFrom(metaByIlpn.get(upper.replace(/^0+/, '')));
        }
      }

      // Prioridade 2: fallback pelo PLT (Coluna P) apenas para o que não veio pelo ILPN
      if ((commSet.size === 0 || deptSet.size === 0) && isCleanMetaToken(pltCode)) {
        const pltUpper = pltCode.trim().toUpperCase();
        const pltEntry = metaByPlt.get(pltUpper);
        if (pltEntry) {
          if (commSet.size === 0) {
            for (const c of pltEntry.commodities) commSet.add(c);
          }
          if (deptSet.size === 0) {
            for (const d of pltEntry.departments) deptSet.add(d);
          }
        }
      }

      return {
        commodities: Array.from(commSet).sort((a, b) =>
          a.localeCompare(b, 'pt-BR', { numeric: true })
        ),
        departments: Array.from(deptSet).sort((a, b) =>
          a.localeCompare(b, 'pt-BR', { numeric: true })
        ),
      };
    };

    if (!isPickingC1KardexEnabled) {
      return {
        byPlt,
        byIlpn,
        previousFileDateIso: '',
        fallbackPltIlpnsByLocDate,
        fallbackPltIlpnsGlobal,
        fallbackLocDateIlpns,
        lookupMetaByIlpnOrPlt,
      };
    }

    const sources: KardexSourceItem[] = [];

    for (const report of generalStockFiles || []) {
      if (!report) continue;
      const reportDateIso = normalizeToIsoDate(
        getGeneralStockReportDateKey(report) || getReportDefaultIsoDate(report) || report.detectedDate || ''
      );
      const reportDateLabel = formatIsoDatePtBr(reportDateIso) || report.detectedDate || '—';
      const sheet =
        report.workbook?.sheets[report.selectedSheetIndex ?? 0] || report.workbook?.sheets[0];
      const preIndexed = report.c1HistoryIndex || sheet?.c1HistoryIndex;
      const pltIlpnPacked = report.pltIlpnPacked;
      if (!preIndexed && !pltIlpnPacked && (!sheet || !sheet.rows || sheet.rows.length === 0)) {
        continue;
      }
      sources.push({
        reportDateIso,
        reportDateLabel,
        uploadedAtIso: report.uploadedAtIso || '',
        preIndexed,
        sheet,
        pltIlpnPacked,
        allowTransientFallback: true,
      });
    }

    for (const snap of snapshots || []) {
      if (!snap) continue;
      const reportDateIso = normalizeToIsoDate(
        getSnapshotReportDateKey(snap) || snap.extractedDate || ''
      );
      const reportDateLabel = formatIsoDatePtBr(reportDateIso) || snap.extractedDate || '—';
      const sheet =
        snap.workbook?.sheets[snap.selectedSheetIndex ?? 0] || snap.workbook?.sheets[0];
      const preIndexed = snap.c1HistoryIndex || sheet?.c1HistoryIndex;
      if (!preIndexed && (!sheet || !sheet.rows || sheet.rows.length === 0)) continue;
      sources.push({
        reportDateIso,
        reportDateLabel,
        uploadedAtIso: snap.extractedAtIso || '',
        preIndexed,
        sheet,
        allowTransientFallback: false,
      });
    }

    for (const kRec of c1KardexFiles || []) {
      if (!kRec || !kRec.reportDateIso) continue;
      const hasEntries =
        Object.keys(kRec.byPlt || {}).length > 0 || Object.keys(kRec.byIlpn || {}).length > 0;
      if (!hasEntries) continue;
      const reportDateIso = normalizeToIsoDate(kRec.reportDateIso);
      sources.push({
        reportDateIso,
        reportDateLabel:
          kRec.reportDateLabel || formatIsoDatePtBr(reportDateIso) || kRec.reportDateIso,
        uploadedAtIso: kRec.uploadedAtIso || '',
        preIndexed: { byPlt: kRec.byPlt || {}, byIlpn: kRec.byIlpn || {} },
        allowTransientFallback: false,
      });
    }

    if (sources.length === 0) {
      return {
        byPlt,
        byIlpn,
        previousFileDateIso: '',
        fallbackPltIlpnsByLocDate,
        fallbackPltIlpnsGlobal,
        fallbackLocDateIlpns,
        lookupMetaByIlpnOrPlt,
      };
    }

    // Ordenação obrigatória da data mais recente para a mais antiga (ex: 08/12 -> 07/12 -> 06/12 -> 05/12...)
    sources.sort((a, b) => {
      const dateCmp = b.reportDateIso.localeCompare(a.reportDateIso);
      if (dateCmp !== 0) return dateCmp;
      return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
    });

    // Data limite padrão caso a Coluna S esteja vazia ou sem data válida:
    // utiliza a data do arquivo imediatamente anterior ao snapshot atual.
    const uniqueReportDatesDesc: string[] = [];
    const seenDates = new Set<string>();
    for (const s of sources) {
      if (s.reportDateIso && !seenDates.has(s.reportDateIso)) {
        seenDates.add(s.reportDateIso);
        uniqueReportDatesDesc.push(s.reportDateIso);
      }
    }
    const activeSnapForDate =
      effectiveAfterSnap || orderedSnapshots[orderedSnapshots.length - 1];
    const activeReportDateIso = activeSnapForDate
      ? normalizeToIsoDate(
          getSnapshotReportDateKey(activeSnapForDate) || activeSnapForDate.extractedDate || ''
        )
      : '';
    const previousFileDateIso = activeReportDateIso
      ? uniqueReportDatesDesc.find((d) => d < activeReportDateIso) || activeReportDateIso
      : uniqueReportDatesDesc[1] || uniqueReportDatesDesc[0] || '';

    const ingestPltC1 = (
      pltKeyUpper: string,
      position: string,
      reportDateIso: string,
      reportDateLabel: string
    ) => {
      if (!pltKeyUpper || !position) return;
      let list = byPlt.get(pltKeyUpper);
      if (!list) {
        list = [];
        byPlt.set(pltKeyUpper, list);
      }
      const existingForDate = list.find((entry) => entry.reportDateIso === reportDateIso);
      if (!existingForDate) {
        list.push({
          position,
          reportDateIso,
          reportDateLabel,
        });
      }
    };

    const ingestIlpnC1 = (
      ilpnKeyUpper: string,
      position: string,
      reportDateIso: string,
      reportDateLabel: string,
      pltCode?: string
    ) => {
      if (!ilpnKeyUpper || !position) return;
      let list = byIlpn.get(ilpnKeyUpper);
      if (!list) {
        list = [];
        byIlpn.set(ilpnKeyUpper, list);
      }
      const existingForDate = list.find((entry) => entry.reportDateIso === reportDateIso);
      if (!existingForDate) {
        list.push({
          position,
          reportDateIso,
          reportDateLabel,
          plt: pltCode || undefined,
        });
      } else if (!existingForDate.plt && pltCode) {
        existingForDate.plt = pltCode;
      }
    };

    let capturedLatestTransientFallback = false;

    for (const src of sources) {
      const {
        reportDateIso,
        reportDateLabel,
        preIndexed,
        sheet,
        pltIlpnPacked,
        allowTransientFallback,
      } = src;

      // 1) Ingestão instantânea a partir do índice C1- preservado no arquivo/IndexedDB
      if (preIndexed) {
        if (preIndexed.byPlt) {
          for (const [pltKey, pos] of Object.entries(preIndexed.byPlt)) {
            const cleanPlt = pltKey.trim().toUpperCase();
            const cleanPos = (pos || '').trim();
            if (cleanPlt && cleanPos) {
              ingestPltC1(cleanPlt, cleanPos, reportDateIso, reportDateLabel);
            }
          }
        }
        if (preIndexed.byIlpn) {
          for (const [ilpnKey, entry] of Object.entries(preIndexed.byIlpn)) {
            if (!entry || !entry.p) continue;
            const cleanIlpn = ilpnKey.trim().toUpperCase();
            const cleanPos = entry.p.trim();
            const cleanPlt = entry.plt ? entry.plt.trim().toUpperCase() : undefined;
            if (cleanIlpn && cleanPos) {
              ingestIlpnC1(
                cleanIlpn,
                cleanPos,
                reportDateIso,
                reportDateLabel,
                cleanPlt
              );
            }
          }
        }
      }

      // 1.5) Ingestão do índice compacto do Estoque Geral (pltIlpnPacked):
      // Cruza ILPN (Coluna E) e PLT (Coluna P) -> Commodities (Coluna G) e Departamento (Coluna K)
      if (typeof pltIlpnPacked === 'string' && pltIlpnPacked.length > 0) {
        const lines = pltIlpnPacked.split('\n');
        for (let i = 0; i < lines.length; i++) {
          const line = lines[i];
          if (!line) continue;
          const parts = line.split('\t');
          if (parts.length < 9) continue;
          const packedPlt = parts[3];
          const packedIlpn = parts[4];
          const commTokens = splitCleanMetaTokens(parts[8]);
          const deptTokens = splitCleanMetaTokens(parts[9]);
          if (commTokens.length === 0 && deptTokens.length === 0) continue;
          ingestMetaForKey(metaByIlpn, packedIlpn, commTokens, deptTokens, true);
          ingestMetaForKey(metaByPlt, packedPlt, commTokens, deptTokens, false);
        }
      }

      // 2) Varredura das linhas brutas (rows) caso o arquivo tenha a planilha completa carregada
      if (!sheet || !sheet.rows || sheet.rows.length === 0) continue;

      const startRow = sheet.hasDetectedHeader ? 1 : 0;
      const { ilpnIdx, pltIdx } = detectIlpnAndPltColumns(sheet);
      let reportHadTransientRows = false;

      for (let r = startRow; r < sheet.rows.length; r++) {
        const row = sheet.rows[r];
        if (!row || row.every((c) => (c?.formatted ?? '').trim() === '')) continue;

        // Indexa sempre a referência ILPN (Coluna E) e PLT (Coluna P) -> Commodities (G) e Departamento (K)
        const rowIlpn =
          normalizeIlpnCode(row[ilpnIdx]) ||
          (ilpnIdx !== 4 ? normalizeIlpnCode(row[4]) : null);
        const rowPlt = normalizePltCode(row[pltIdx]);
        const rowCommTokens = splitCleanMetaTokens(normalizeIlpnCode(row[6]));
        const rowDeptTokens = splitCleanMetaTokens(normalizeIlpnCode(row[10]));
        if (rowCommTokens.length > 0 || rowDeptTokens.length > 0) {
          ingestMetaForKey(metaByIlpn, rowIlpn, rowCommTokens, rowDeptTokens, true);
          ingestMetaForKey(metaByPlt, rowPlt, rowCommTokens, rowDeptTokens, false);
        }

        const rawPos = (row[2]?.formatted || String(row[2]?.raw ?? '')).trim(); // Coluna C = Location ID
        if (!rawPos) continue;

        // Antes de ignorar posições "C1-", indexar no Kardex somente leitura
        if (isC1Position(rawPos)) {
          const cleanPlt = rowPlt ? rowPlt.trim().toUpperCase() : undefined;
          const cleanIlpn = rowIlpn ? rowIlpn.trim().toUpperCase() : undefined;

          if (cleanPlt) {
            ingestPltC1(cleanPlt, rawPos.trim(), reportDateIso, reportDateLabel);
          }
          if (cleanIlpn) {
            ingestIlpnC1(
              cleanIlpn,
              rawPos.trim(),
              reportDateIso,
              reportDateLabel,
              cleanPlt
            );
          }

          // Continua ignorando a linha C1- para nunca afetar os saldos transitórios
          continue;
        }

        const normUpper = rawPos
          .toUpperCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .trim();
        if (/^C[1-5]/.test(normUpper)) continue;

        // Enriquecimento somente leitura de ILPNs para todas as posições transitórias (nunca altera totais)
        if (allowTransientFallback && !capturedLatestTransientFallback) {
          const classification =
            moduleKind === 'recebimento'
              ? classifyRecebimentoPosition(rawPos)
              : classifyTransientPosition(rawPos);
          const fallbackLocCode = classification?.normalizedCode || normUpper;
          if (!fallbackLocCode) continue;

          const qty = parseFlexibleNumber(row[11]?.raw ?? row[11]?.formatted ?? 0, true);
          if (qty < 0) continue;

          reportHadTransientRows = true;

          const ilpnCode = rowIlpn;
          if (!ilpnCode) continue;

          const pltCode = rowPlt ?? undefined;
          const parsedColS = parseFlexibleDate(row[18]);
          const dateKey = parsedColS.isCalendarDate ? parsedColS.key : reportDateIso;

          const locDateKey = `${fallbackLocCode}__${dateKey}`;
          let locDateEntry = fallbackLocDateIlpns.get(locDateKey);
          if (!locDateEntry) {
            locDateEntry = {};
            fallbackLocDateIlpns.set(locDateKey, locDateEntry);
          }
          const prevIlpn = locDateEntry[ilpnCode];
          if (!prevIlpn) {
            locDateEntry[ilpnCode] = { qty, plt: pltCode };
          } else {
            prevIlpn.qty += qty;
            if (!prevIlpn.plt && pltCode) prevIlpn.plt = pltCode;
          }

          if (pltCode) {
            const pltUpper = pltCode.toUpperCase();
            const specificKey = `${fallbackLocCode}__${dateKey}__${pltUpper}`;
            let specMap = fallbackPltIlpnsByLocDate.get(specificKey);
            if (!specMap) {
              specMap = {};
              fallbackPltIlpnsByLocDate.set(specificKey, specMap);
            }
            specMap[ilpnCode] = (specMap[ilpnCode] || 0) + qty;

            let globalMap = fallbackPltIlpnsGlobal.get(pltUpper);
            if (!globalMap) {
              globalMap = {};
              fallbackPltIlpnsGlobal.set(pltUpper, globalMap);
            }
            globalMap[ilpnCode] = (globalMap[ilpnCode] || 0) + qty;
          }
        }
      }

      if (allowTransientFallback && reportHadTransientRows) {
        capturedLatestTransientFallback = true;
      }
    }

    return {
      byPlt,
      byIlpn,
      previousFileDateIso,
      fallbackPltIlpnsByLocDate,
      fallbackPltIlpnsGlobal,
      fallbackLocDateIlpns,
      lookupMetaByIlpnOrPlt,
    };
  }, [
    generalStockFiles,
    snapshots,
    c1KardexFiles,
    isPickingC1KardexEnabled,
    moduleKind,
    effectiveAfterSnap,
    orderedSnapshots,
  ]);

  const deadlineTiers = useMemo(() => {
    const refMs = Date.now();
    interface TierLocEntry {
      code: string;
      family: TransientFamily;
      qty: number;
      rowCount: number;
    }
    interface TierDateRecordEntry {
      rowNumber: number;
      rawPosition: string;
      normalizedCode: string;
      family: TransientFamily;
      dateKey: string;
      dateLabel: string;
      dateSortValue: number;
      isCalendarDate: boolean;
      quantity: number;
      plts: Record<string, number>;
      pltCount: number;
      pltIlpns: Record<string, Record<string, number>>;
      ilpns: Record<string, { qty: number; plt?: string }>;
      ilpnCount: number;
      commodities: string[];
      departments: string[];
      pltMeta: Record<string, { commodities: string[]; departments: string[] }>;
      ilpnMeta: Record<string, { commodities: string[]; departments: string[] }>;
      color: string;
      sharePct: number;
    }
    const isValidCodeString = (val: string | undefined | null): val is string => {
      if (!val) return false;
      const trimmed = val.trim();
      if (!trimmed) return false;
      const upper = trimmed.toUpperCase();
      return (
        trimmed !== '-' &&
        trimmed !== '—' &&
        trimmed !== '–' &&
        upper !== 'N/A' &&
        upper !== 'NA' &&
        upper !== 'NULL' &&
        upper !== 'UNDEFINED'
      );
    };

    const buckets: Record<
      ActiveTimeAlertTier,
      {
        qty: number;
        rowCount: number;
        locationMap: Map<string, TierLocEntry>;
        dateLocMap: Map<
          string,
          {
            rowNumber: number;
            rawPosition: string;
            normalizedCode: string;
            family: TransientFamily;
            dateKey: string;
            dateLabel: string;
            dateSortValue: number;
            isCalendarDate: boolean;
            quantity: number;
            plts: Record<string, number>;
            pltIlpns: Record<string, Record<string, number>>;
            ilpns: Record<string, { qty: number; plt?: string }>;
            commodities: Set<string>;
            departments: Set<string>;
            pltMeta: Record<string, { commodities: Set<string>; departments: Set<string> }>;
            ilpnMeta: Record<string, { commodities: Set<string>; departments: Set<string> }>;
          }
        >;
      }
    > = {
      decision_48h: { qty: 0, rowCount: 0, locationMap: new Map(), dateLocMap: new Map() },
      critical_7d: { qty: 0, rowCount: 0, locationMap: new Map(), dateLocMap: new Map() },
      adjustable_over_7d: { qty: 0, rowCount: 0, locationMap: new Map(), dateLocMap: new Map() },
    };
    let totalQty = 0;

    // Preserva integralmente scopedActiveRecords como única fonte de verdade para os totais dos cards de PRAZOS
    const sourceRecords = scopedActiveRecords;

    // Varredura completa (100% das linhas): agrupa por Local (Coluna C) + Data (Coluna S)
    // e acumula TODOS os PLTs distintos da Coluna P (Parent LPN ID) e ILPNs da Coluna E
    for (const rec of sourceRecords) {
      if (rec.quantity < 0) continue;
      const tier = classifyCalendarDateTier(rec.dateKey, rec.isCalendarDate, refMs);
      if (tier === 'undated') continue;
      const b = buckets[tier];
      b.qty += rec.quantity;
      b.rowCount += 1;
      totalQty += rec.quantity;

      const locExisting = b.locationMap.get(rec.normalizedCode) || {
        code: rec.normalizedCode,
        family: rec.family,
        qty: 0,
        rowCount: 0,
      };
      locExisting.qty += rec.quantity;
      locExisting.rowCount += 1;
      b.locationMap.set(rec.normalizedCode, locExisting);

      const dlKey = `${rec.normalizedCode}__${rec.dateKey}`;
      let dlExisting = b.dateLocMap.get(dlKey);
      if (!dlExisting) {
        dlExisting = {
          rowNumber: rec.rowNumber,
          rawPosition:
            rec.variation === 'Única'
              ? rec.normalizedCode
              : (rec.rawPosition || '').trim() || rec.normalizedCode,
          normalizedCode: rec.normalizedCode,
          family: rec.family,
          dateKey: rec.dateKey,
          dateLabel: rec.dateLabel,
          dateSortValue: rec.dateSortValue,
          isCalendarDate: Boolean(rec.isCalendarDate),
          quantity: 0,
          plts: {},
          pltIlpns: {},
          ilpns: {},
          commodities: new Set<string>(),
          departments: new Set<string>(),
          pltMeta: {},
          ilpnMeta: {},
        };
        b.dateLocMap.set(dlKey, dlExisting);
      }

      dlExisting.quantity += rec.quantity;
      if (rec.rowNumber < dlExisting.rowNumber) {
        dlExisting.rowNumber = rec.rowNumber;
      }

      const cleanPlt = isValidCodeString(rec.plt) ? rec.plt.trim() : undefined;
      const cleanIlpn = isValidCodeString(rec.ilpn) ? rec.ilpn.trim() : undefined;
      const commodityTokens = isValidCodeString(rec.commodity)
        ? rec.commodity
            .split(/\s*\/\s*|\n/)
            .map((t) => t.trim())
            .filter((t) => isValidCodeString(t))
        : [];
      const departmentTokens = isValidCodeString(rec.department)
        ? rec.department
            .split(/\s*\/\s*|\n/)
            .map((t) => t.trim())
            .filter((t) => isValidCodeString(t))
        : [];

      for (const token of commodityTokens) dlExisting.commodities.add(token);
      for (const token of departmentTokens) dlExisting.departments.add(token);

      if (cleanPlt && (commodityTokens.length > 0 || departmentTokens.length > 0)) {
        if (!dlExisting.pltMeta[cleanPlt]) {
          dlExisting.pltMeta[cleanPlt] = {
            commodities: new Set<string>(),
            departments: new Set<string>(),
          };
        }
        for (const token of commodityTokens) dlExisting.pltMeta[cleanPlt]!.commodities.add(token);
        for (const token of departmentTokens) dlExisting.pltMeta[cleanPlt]!.departments.add(token);
      }

      if (cleanIlpn && (commodityTokens.length > 0 || departmentTokens.length > 0)) {
        if (!dlExisting.ilpnMeta[cleanIlpn]) {
          dlExisting.ilpnMeta[cleanIlpn] = {
            commodities: new Set<string>(),
            departments: new Set<string>(),
          };
        }
        for (const token of commodityTokens) dlExisting.ilpnMeta[cleanIlpn]!.commodities.add(token);
        for (const token of departmentTokens) dlExisting.ilpnMeta[cleanIlpn]!.departments.add(token);
      }

      if (rec.plts && typeof rec.plts === 'object') {
        for (const [codigoPLT, qtdPlt] of Object.entries(rec.plts)) {
          if (!isValidCodeString(codigoPLT)) continue;
          const cleanCode = codigoPLT.trim();
          dlExisting.plts[cleanCode] =
            (dlExisting.plts[cleanCode] || 0) + (Number.isFinite(qtdPlt) ? qtdPlt : 0);
        }
      } else if (cleanPlt) {
        dlExisting.plts[cleanPlt] = (dlExisting.plts[cleanPlt] || 0) + rec.quantity;
      }

      if (cleanIlpn) {
        const existingIlpn = dlExisting.ilpns[cleanIlpn];
        if (!existingIlpn) {
          dlExisting.ilpns[cleanIlpn] = { qty: rec.quantity, plt: cleanPlt };
        } else {
          existingIlpn.qty += rec.quantity;
          if (!existingIlpn.plt && cleanPlt) existingIlpn.plt = cleanPlt;
        }

        if (cleanPlt) {
          if (!dlExisting.pltIlpns[cleanPlt]) {
            dlExisting.pltIlpns[cleanPlt] = {};
          }
          dlExisting.pltIlpns[cleanPlt][cleanIlpn] =
            (dlExisting.pltIlpns[cleanPlt][cleanIlpn] || 0) + rec.quantity;
        }
      }
    }

    const toStat = (tier: ActiveTimeAlertTier) => {
      const b = buckets[tier];
      const tierPositive = Math.max(0, b.qty);
      const groups = Array.from(b.locationMap.values())
        .sort((x, y) => Math.abs(y.qty) - Math.abs(x.qty))
        .map((g, idx) => ({
          ...g,
          color: getLocationColor(g.code, idx, g.family) || FAMILY_COLORS[g.family],
          sharePct: tierPositive > 0 && g.qty > 0 ? (g.qty / tierPositive) * 100 : 0,
        }));
      const groupColorMap = new Map(groups.map((g) => [g.code, g.color]));

      const recordsList: TierDateRecordEntry[] = Array.from(b.dateLocMap.values())
        .map((dl) => {
          const sortedEntries = Object.entries(dl.plts).sort(
            (x, y) => y[1] - x[1] || x[0].localeCompare(y[0], 'pt-BR', { numeric: true })
          );
          const sortedPlts: Record<string, number> = {};
          const sortedPltIlpns: Record<string, Record<string, number>> = {};

          for (const [code, pQty] of sortedEntries) {
            sortedPlts[code] = pQty;

            let rawIlpnMap: Record<string, number> | undefined = dl.pltIlpns[code];
            if ((!rawIlpnMap || Object.keys(rawIlpnMap).length === 0) && isPickingC1KardexEnabled) {
              const codeUpper = code.toUpperCase();
              rawIlpnMap =
                c1KardexData.fallbackPltIlpnsByLocDate.get(
                  `${dl.normalizedCode}__${dl.dateKey}__${codeUpper}`
                ) || c1KardexData.fallbackPltIlpnsGlobal.get(codeUpper);
            }

            if (rawIlpnMap && Object.keys(rawIlpnMap).length > 0) {
              const orderedChildIlpns: Record<string, number> = {};
              Object.entries(rawIlpnMap)
                .sort((x, y) => y[1] - x[1] || x[0].localeCompare(y[0], 'pt-BR', { numeric: true }))
                .forEach(([ilpnKey, ilpnQty]) => {
                  orderedChildIlpns[ilpnKey] = ilpnQty;
                });
              sortedPltIlpns[code] = orderedChildIlpns;
            }
          }

          let rawDateIlpns = dl.ilpns;
          if (Object.keys(rawDateIlpns).length === 0 && isPickingC1KardexEnabled) {
            const fallbackMap = c1KardexData.fallbackLocDateIlpns.get(
              `${dl.normalizedCode}__${dl.dateKey}`
            );
            if (fallbackMap) {
              rawDateIlpns = fallbackMap;
            }
          }

          const sortedIlpnsEntries = Object.entries(rawDateIlpns).sort(
            (x, y) => y[1].qty - x[1].qty || x[0].localeCompare(y[0], 'pt-BR', { numeric: true })
          );
          const sortedIlpns: Record<string, { qty: number; plt?: string }> = {};
          for (const [ilpnCode, info] of sortedIlpnsEntries) {
            sortedIlpns[ilpnCode] = info;
          }

          const ensurePltMeta = (code: string) => {
            if (!dl.pltMeta[code]) {
              dl.pltMeta[code] = {
                commodities: new Set<string>(),
                departments: new Set<string>(),
              };
            }
            return dl.pltMeta[code]!;
          };

          const ensureIlpnMeta = (code: string) => {
            if (!dl.ilpnMeta[code]) {
              dl.ilpnMeta[code] = {
                commodities: new Set<string>(),
                departments: new Set<string>(),
              };
            }
            return dl.ilpnMeta[code]!;
          };

          // Enriquecimento automático pela referência ILPN (Coluna E) -> Commodities (G) e Departamento (K)
          if (isPickingC1KardexEnabled) {
            // 1) ILPNs diretos na data
            for (const [ilpnCode, info] of sortedIlpnsEntries) {
              const existing = dl.ilpnMeta[ilpnCode];
              const missingComm = !existing || existing.commodities.size === 0;
              const missingDept = !existing || existing.departments.size === 0;
              if (missingComm || missingDept) {
                const ext = c1KardexData.lookupMetaByIlpnOrPlt(ilpnCode, info.plt);
                if (ext.commodities.length > 0 || ext.departments.length > 0) {
                  const target = ensureIlpnMeta(ilpnCode);
                  if (missingComm) {
                    for (const c of ext.commodities) {
                      target.commodities.add(c);
                      dl.commodities.add(c);
                      if (info.plt) ensurePltMeta(info.plt).commodities.add(c);
                    }
                  }
                  if (missingDept) {
                    for (const d of ext.departments) {
                      target.departments.add(d);
                      dl.departments.add(d);
                      if (info.plt) ensurePltMeta(info.plt).departments.add(d);
                    }
                  }
                }
              }
            }

            // 2) PLTs e seus ILPNs filhos (Coluna E)
            for (const [pltCode] of sortedEntries) {
              const childMap = sortedPltIlpns[pltCode];
              if (childMap) {
                for (const ilpnCode of Object.keys(childMap)) {
                  const existingIlpn = dl.ilpnMeta[ilpnCode];
                  const missingComm = !existingIlpn || existingIlpn.commodities.size === 0;
                  const missingDept = !existingIlpn || existingIlpn.departments.size === 0;
                  if (missingComm || missingDept) {
                    const ext = c1KardexData.lookupMetaByIlpnOrPlt(ilpnCode);
                    if (ext.commodities.length > 0 || ext.departments.length > 0) {
                      const targetIlpn = ensureIlpnMeta(ilpnCode);
                      const targetPlt = ensurePltMeta(pltCode);
                      if (missingComm) {
                        for (const c of ext.commodities) {
                          targetIlpn.commodities.add(c);
                          targetPlt.commodities.add(c);
                          dl.commodities.add(c);
                        }
                      }
                      if (missingDept) {
                        for (const d of ext.departments) {
                          targetIlpn.departments.add(d);
                          targetPlt.departments.add(d);
                          dl.departments.add(d);
                        }
                      }
                    }
                  } else if (existingIlpn) {
                    const targetPlt = ensurePltMeta(pltCode);
                    for (const c of existingIlpn.commodities) targetPlt.commodities.add(c);
                    for (const d of existingIlpn.departments) targetPlt.departments.add(d);
                  }
                }
              }

              // Fallback por PLT caso o PLT não tenha ILPNs filhos ou algum campo ainda falte
              const existingPlt = dl.pltMeta[pltCode];
              const missingPltComm = !existingPlt || existingPlt.commodities.size === 0;
              const missingPltDept = !existingPlt || existingPlt.departments.size === 0;
              if (missingPltComm || missingPltDept) {
                const extPlt = c1KardexData.lookupMetaByIlpnOrPlt(undefined, pltCode);
                if (extPlt.commodities.length > 0 || extPlt.departments.length > 0) {
                  const targetPlt = ensurePltMeta(pltCode);
                  if (missingPltComm) {
                    for (const c of extPlt.commodities) {
                      targetPlt.commodities.add(c);
                      dl.commodities.add(c);
                    }
                  }
                  if (missingPltDept) {
                    for (const d of extPlt.departments) {
                      targetPlt.departments.add(d);
                      dl.departments.add(d);
                    }
                  }
                }
              }
            }
          }

          const sortAlpha = (s: Set<string>) =>
            Array.from(s).sort((x, y) => x.localeCompare(y, 'pt-BR', { numeric: true }));

          const serializedPltMeta: Record<string, { commodities: string[]; departments: string[] }> = {};
          for (const [k, m] of Object.entries(dl.pltMeta)) {
            serializedPltMeta[k] = {
              commodities: sortAlpha(m.commodities),
              departments: sortAlpha(m.departments),
            };
          }

          const serializedIlpnMeta: Record<string, { commodities: string[]; departments: string[] }> = {};
          for (const [k, m] of Object.entries(dl.ilpnMeta)) {
            serializedIlpnMeta[k] = {
              commodities: sortAlpha(m.commodities),
              departments: sortAlpha(m.departments),
            };
          }

          return {
            rowNumber: dl.rowNumber,
            rawPosition: dl.rawPosition,
            normalizedCode: dl.normalizedCode,
            family: dl.family,
            dateKey: dl.dateKey,
            dateLabel: dl.dateLabel,
            dateSortValue: dl.dateSortValue,
            isCalendarDate: dl.isCalendarDate,
            quantity: dl.quantity,
            plts: sortedPlts,
            pltCount: sortedEntries.length,
            pltIlpns: sortedPltIlpns,
            ilpns: sortedIlpns,
            ilpnCount: sortedIlpnsEntries.length,
            commodities: sortAlpha(dl.commodities),
            departments: sortAlpha(dl.departments),
            pltMeta: serializedPltMeta,
            ilpnMeta: serializedIlpnMeta,
            color: groupColorMap.get(dl.normalizedCode) || FAMILY_COLORS[dl.family],
            sharePct: tierPositive > 0 && dl.quantity > 0 ? (dl.quantity / tierPositive) * 100 : 0,
          };
        })
        .sort((x, y) => y.dateSortValue - x.dateSortValue || x.rowNumber - y.rowNumber);

      const totalPltsCount = recordsList.reduce((acc, item) => acc + item.pltCount, 0);

      return {
        qty: b.qty,
        rowCount: b.rowCount,
        locationsCount: b.locationMap.size,
        recordsCount: recordsList.length,
        totalPltsCount,
        groups,
        recordsList,
        sharePct: totalQty > 0 && b.qty > 0 ? (b.qty / totalQty) * 100 : 0,
      };
    };

    return {
      decision48h: toStat('decision_48h'),
      critical7d: toStat('critical_7d'),
      adjustableOver7d: toStat('adjustable_over_7d'),
    };
  }, [scopedActiveRecords, c1KardexData, isPickingC1KardexEnabled]);

  const tierFilteredActiveRecords = useMemo(() => {
    if (selectedTier === 'ALL') return scopedActiveRecords;
    const refMs = Date.now();
    return scopedActiveRecords.filter(
      (rec) =>
        rec.quantity >= 0 &&
        classifyCalendarDateTier(rec.dateKey, rec.isCalendarDate, refMs) === selectedTier
    );
  }, [scopedActiveRecords, selectedTier]);

  const days = useMemo(() => {
    if (compareScope === 'before_and_after' && selectedTier === 'ALL') {
      return activeExtraction.days;
    }
    const allowedKeys = new Set(tierFilteredActiveRecords.map((r) => r.dateKey));
    return activeExtraction.days.filter((d) => {
      if (selectedTier !== 'ALL' && !allowedKeys.has(d.key)) return false;
      if (compareScope === 'until_13') {
        return d.isCalendarDate ? d.key <= cutoffDateKey : true;
      }
      if (compareScope === 'after_13') {
        return d.isCalendarDate ? d.key > cutoffDateKey : allowedKeys.has(d.key);
      }
      return true;
    });
  }, [activeExtraction.days, tierFilteredActiveRecords, compareScope, cutoffDateKey, selectedTier]);

  // Build grand totals (current pending), per-location cards, and daily/weekly chart buckets from origin-date file totals
  const {
    grandTotalQty,
    familyTotals,
    locationCards,
    dailyBuckets,
    weeklyBuckets,
    chartLocations,
  } = useMemo(() => {
    const locMap = new Map<
      string,
      {
        code: string;
        family: TransientFamily;
        totalQty: number;
        byDay: Record<string, number>;
        records: TransientRecord[];
      }
    >();

    const famTotals: Record<TransientFamily, number> = {
      PICSHORT: 0,
      SUBIDA: 0,
      RUA: 0,
      SORTER: 0,
    };

    let grandTotal = 0;

    for (const rec of tierFilteredActiveRecords) {
      grandTotal += rec.quantity;
      famTotals[rec.family] += rec.quantity;

      let item = locMap.get(rec.normalizedCode);
      if (!item) {
        item = {
          code: rec.normalizedCode,
          family: rec.family,
          totalQty: 0,
          byDay: {},
          records: [],
        };
        locMap.set(rec.normalizedCode, item);
      }
      item.totalQty += rec.quantity;
      item.byDay[rec.dateKey] = (item.byDay[rec.dateKey] || 0) + rec.quantity;
      item.records.push(rec);
    }

    // For Comparativo por data:
    // From 14/11 onwards, each date uses the total recorded on the last date of that date's own file (preserving <= 13/11 baseline)
    const rawChartSourceRecords =
      orderedSnapshots.length >= 2 && baseRecords.length > 0
        ? baseRecords
        : activeExtraction.records;

    const scopeChartRecords =
      compareScope === 'before_and_after'
        ? rawChartSourceRecords
        : compareScope === 'until_13'
          ? rawChartSourceRecords.filter((rec) =>
              rec.isCalendarDate ? rec.dateKey <= cutoffDateKey : true
            )
          : rawChartSourceRecords.filter(
              (rec) => rec.isCalendarDate && rec.dateKey > cutoffDateKey
            );

    const chartSourceRecords =
      selectedTier === 'ALL'
        ? scopeChartRecords
        : scopeChartRecords.filter(
            (rec) =>
              rec.quantity >= 0 &&
              classifyCalendarDateTier(rec.dateKey, rec.isCalendarDate) === selectedTier
          );

    const chartDayMap = new Map<
      string,
      { key: string; label: string; sortValue: number; isCalendarDate: boolean }
    >();
    const chartLocVolumeMap = new Map<
      string,
      {
        code: string;
        family: TransientFamily;
        totalQty: number;
        byDay: Record<string, number>;
      }
    >();

    for (const rec of chartSourceRecords) {
      if (!chartDayMap.has(rec.dateKey)) {
        chartDayMap.set(rec.dateKey, {
          key: rec.dateKey,
          label: rec.dateLabel,
          sortValue: rec.dateSortValue,
          isCalendarDate: rec.isCalendarDate,
        });
      }
      let cLoc = chartLocVolumeMap.get(rec.normalizedCode);
      if (!cLoc) {
        cLoc = {
          code: rec.normalizedCode,
          family: rec.family,
          totalQty: 0,
          byDay: {},
        };
        chartLocVolumeMap.set(rec.normalizedCode, cLoc);
      }
      cLoc.totalQty += rec.quantity;
      cLoc.byDay[rec.dateKey] = (cLoc.byDay[rec.dateKey] || 0) + rec.quantity;
    }

    const sortedChartDays = Array.from(chartDayMap.values()).sort((a, b) => {
      if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
      return a.label.localeCompare(b.label, 'pt-BR');
    });

    // Build stable color list covering both current pending cards and historical chart series
    const unionLocs = new Map<string, { code: string; family: TransientFamily; vol: number }>();
    for (const loc of locMap.values()) {
      unionLocs.set(loc.code, { code: loc.code, family: loc.family, vol: loc.totalQty });
    }
    for (const cLoc of chartLocVolumeMap.values()) {
      if (!unionLocs.has(cLoc.code)) {
        unionLocs.set(cLoc.code, { code: cLoc.code, family: cLoc.family, vol: cLoc.totalQty });
      }
    }
    const sortedUnion = Array.from(unionLocs.values()).sort((a, b) => b.vol - a.vol);
    const colorByCode = new Map<string, string>();
    sortedUnion.forEach((item, idx) => {
      colorByCode.set(item.code, getLocationColor(item.code, idx, item.family));
    });

    const sortedLocs = Array.from(locMap.values()).sort((a, b) => b.totalQty - a.totalQty);
    const cards: LocationCardItem[] = sortedLocs.map((loc, idx) => ({
      code: loc.code,
      family: loc.family,
      color: colorByCode.get(loc.code) || getLocationColor(loc.code, idx, loc.family),
      totalQty: loc.totalQty,
      series: sortedChartDays.map(
        (d) => chartLocVolumeMap.get(loc.code)?.byDay[d.key] ?? loc.byDay[d.key] ?? 0
      ),
      records: loc.records,
    }));

    const seriesList: StackedLocationSeries[] = Array.from(chartLocVolumeMap.values())
      .sort((a, b) => b.totalQty - a.totalQty)
      .map((cLoc, idx) => ({
        code: cLoc.code,
        color: colorByCode.get(cLoc.code) || getLocationColor(cLoc.code, idx, cLoc.family),
      }));

    const dBuckets: StackedDateBucket[] = sortedChartDays.map((d) => {
      const values: Record<string, number> = {};
      let total = 0;
      for (const s of seriesList) {
        const val = chartLocVolumeMap.get(s.code)?.byDay[d.key] || 0;
        values[s.code] = val;
        total += val;
      }
      return {
        key: d.key,
        label: d.label,
        shortLabel: getShortDayLabel(d.label),
        values,
        total,
      };
    });

    const wMap = new Map<string, StackedDateBucket>();
    for (const db of dBuckets) {
      const { key, label, shortLabel } = getWeekBucketKeyAndLabel(db.key, db.label);
      let wb = wMap.get(key);
      if (!wb) {
        wb = { key, label, shortLabel, values: {}, total: 0 };
        wMap.set(key, wb);
      }
      for (const s of seriesList) {
        wb.values[s.code] = (wb.values[s.code] || 0) + (db.values[s.code] || 0);
      }
      wb.total += db.total;
    }

    const sortedWeeklyBuckets = Array.from(wMap.values()).sort((a, b) =>
      a.key.localeCompare(b.key)
    );

    return {
      grandTotalQty: grandTotal,
      familyTotals: famTotals,
      locationCards: cards,
      dailyBuckets: dBuckets,
      weeklyBuckets: sortedWeeklyBuckets,
      chartLocations: seriesList,
    };
  }, [
    tierFilteredActiveRecords,
    activeExtraction.records,
    orderedSnapshots.length,
    baseRecords,
    compareScope,
    cutoffDateKey,
    selectedTier,
  ]);

  const locationSeries = chartLocations;

  const isPickingUserRankingEnabled = !isRecebimentoMode && !isExpedicaoMode;

  const overviewUserScopedRecords = useMemo(() => {
    if (!isPickingUserRankingEnabled) return [];
    if (overviewUserLocationFilter === 'ALL') return tierFilteredActiveRecords;
    return tierFilteredActiveRecords.filter(
      (r) => r.normalizedCode === overviewUserLocationFilter
    );
  }, [isPickingUserRankingEnabled, tierFilteredActiveRecords, overviewUserLocationFilter]);

  const overviewUserRanking = useMemo(
    () => computePickingUserRanking(overviewUserScopedRecords),
    [overviewUserScopedRecords]
  );

  const filteredOverviewRanking = useMemo(() => {
    const q = overviewUserSearch.trim().toUpperCase();
    if (!q) return overviewUserRanking.ranking;
    return overviewUserRanking.ranking.filter(
      (entry) =>
        entry.user.toUpperCase().includes(q) ||
        entry.ilpnsList.some((ilpn) => ilpn.toUpperCase().includes(q)) ||
        entry.locations.some((loc) => loc.toUpperCase().includes(q)) ||
        entry.dates.some((d) => d.toUpperCase().includes(q))
    );
  }, [overviewUserRanking.ranking, overviewUserSearch]);

  const auditDateFilteredRecords = useMemo(() => {
    if (!auditLocation) return [];
    if (auditDateFilter === 'ALL') return auditLocation.records;
    return auditLocation.records.filter((r) => r.dateKey === auditDateFilter);
  }, [auditLocation, auditDateFilter]);

  const auditUserRanking = useMemo(
    () => computePickingUserRanking(auditDateFilteredRecords),
    [auditDateFilteredRecords]
  );

  const filteredAuditRecords = useMemo(() => {
    let list = auditDateFilteredRecords;
    if (auditUserFilter !== 'ALL') {
      const target = auditUserFilter.trim().toUpperCase();
      list = list.filter((r) => (r.user || '').replace(/\s+/g, ' ').trim().toUpperCase() === target);
    }
    const q = auditSearch.trim().toUpperCase();
    if (q) {
      list = list.filter((r) => {
        const u = (r.user || '').toUpperCase();
        const ilpn = (r.ilpn || '').toUpperCase();
        const plt = (r.plt || '').toUpperCase();
        const pos = (r.rawPosition || '').toUpperCase();
        const dt = (r.dateLabel || '').toUpperCase();
        return u.includes(q) || ilpn.includes(q) || plt.includes(q) || pos.includes(q) || dt.includes(q);
      });
    }
    return list;
  }, [auditDateFilteredRecords, auditUserFilter, auditSearch]);

  const handleExportOverviewUserRanking = async (specificUser?: string) => {
    if (isExportingUserRankExcel) return;
    setIsExportingUserRankExcel(true);
    try {
      const sourceRecords = specificUser
        ? overviewUserScopedRecords.filter(
            (r) =>
              (r.user || '').replace(/\s+/g, ' ').trim().toUpperCase() ===
              specificUser.trim().toUpperCase()
          )
        : overviewUserScopedRecords;
      const locLabel =
        overviewUserLocationFilter === 'ALL'
          ? 'Todos os Locais (PICKING)'
          : overviewUserLocationFilter;
      await exportPickingUserRankingToExcel({
        title: specificUser
          ? `RANKING DE USUÁRIOS · ${specificUser} (${locLabel})`
          : `RANKING DE USUÁRIOS · PICKING (${locLabel})`,
        locationLabel: locLabel,
        userFilterLabel: specificUser || 'Todos os usuários',
        snapshotLabel: effectiveAfterSnap?.label || currShort,
        records: sourceRecords,
        accentHex,
      });
    } finally {
      setIsExportingUserRankExcel(false);
    }
  };

  const handleExportAuditLocationExcel = async () => {
    if (!auditLocation || isExportingAuditExcel) return;
    setIsExportingAuditExcel(true);
    try {
      const selectedDayObj =
        auditDateFilter !== 'ALL' ? days.find((d) => d.key === auditDateFilter) : undefined;
      await exportPickingUserRankingToExcel({
        title: `RANKING DE USUÁRIOS E ILPNs · ${auditLocation.code}`,
        locationLabel: auditLocation.code,
        dateFilterLabel: selectedDayObj ? selectedDayObj.label : 'Todas as datas',
        userFilterLabel: auditUserFilter === 'ALL' ? 'Todos os usuários' : auditUserFilter,
        snapshotLabel: effectiveAfterSnap?.label || currShort,
        records: filteredAuditRecords,
        accentHex,
      });
    } finally {
      setIsExportingAuditExcel(false);
    }
  };

  const isSorterMode = criteria.positionMatchMode === 'empty_col_c';
  const canEditSectorCols =
    isExpedicaoMode &&
    !readOnly &&
    Boolean(onUpdateSectorCriteria) &&
    columns.length > 0 &&
    !effectiveAfterSnap?.workbook.sheets[0]?.isCloudCompact;

  return (
    <div className="space-y-6">
      {/* Unified Minimal Executive Hero Card */}
      <div
        className="glow-card relative z-20 rounded-2xl border border-white/[0.08] bg-[#101217]/55 px-6 py-5 backdrop-blur-md"
        style={{ '--beam-delay': '0s', '--beam-speed': '7s' } as React.CSSProperties}
      >
        <div className="pointer-events-none absolute inset-0 overflow-hidden rounded-2xl">
          <div
            className="absolute inset-y-3 left-0 w-1 rounded-r-full"
            style={{ backgroundColor: accentHex }}
          />
        </div>

        {/* Discreet Top Bar: Minimalist Period & Reference Filter */}
        {orderedSnapshots.length >= 1 && baselineSnap && effectiveAfterSnap && (
          <div className="mb-4 flex flex-wrap items-center justify-between gap-2 border-b border-white/[0.06] pb-2.5">
            <div className="flex items-center gap-2 font-mono text-[10px] tracking-wider text-slate-500">
              <span>
                {isSectorMode
                  ? `RESUMO DO ${sectorLabelUpper}`
                  : isSorterMode
                    ? 'RESUMO DO SORTER'
                    : 'RESUMO DO INVENTÁRIO'}
              </span>
              <span className="text-slate-600">·</span>
              <span className="text-slate-400">
                {compareScope === 'until_13'
                  ? `Base ${baseShort} → ${currShort} (≤ ${cutoffShort})`
                  : compareScope === 'after_13'
                    ? `Entradas > ${cutoffShort} → ${currShort}`
                    : `Base ${baseShort} → ${currShort}`}
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center rounded-full border border-white/[0.07] bg-[#0B0D11]/70 p-0.5 font-mono text-[10px]">
                <button
                  type="button"
                  onClick={() => setCompareScope('before_and_after')}
                  className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                    compareScope === 'before_and_after'
                      ? 'bg-white/15 font-semibold text-white'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  Geral
                </button>
                <button
                  type="button"
                  onClick={() => setCompareScope('until_13')}
                  className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                    compareScope === 'until_13'
                      ? 'bg-white/15 font-semibold text-white'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  Até {cutoffShort}
                </button>
                <button
                  type="button"
                  onClick={() => setCompareScope('after_13')}
                  className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                    compareScope === 'after_13'
                      ? 'bg-white/15 font-semibold text-white'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  Após {cutoffShort}
                </button>
              </div>

              {postBaselineSnapshots.length > 1 && (
                <DateMultiPicker
                  mode="single"
                  align="right"
                  prefixLabel="Ref:"
                  allowClear={false}
                  availableDays={refDateOptions}
                  selectedDateKeys={[getSnapshotFinalDateKey(effectiveAfterSnap)]}
                  onChange={(keys) => {
                    const chosenKey = keys[0];
                    const match = postBaselineSnapshots.find(
                      (s) => getSnapshotFinalDateKey(s) === chosenKey
                    );
                    if (match) setCustomAfterState({ key: resetKey, value: match.id });
                  }}
                  accentHex={accentHex}
                />
              )}

              {canEditSectorCols && (
                <button
                  type="button"
                  onClick={() => setShowSectorColumns((prev) => !prev)}
                  className={`inline-flex items-center gap-1 rounded-full border px-2.5 py-0.5 font-mono text-[10px] transition-colors whitespace-nowrap shrink-0 ${
                    showSectorColumns
                      ? 'border-white/30 bg-white/15 text-white'
                      : 'border-white/[0.08] text-slate-400 hover:bg-white/[0.06] hover:text-white'
                  }`}
                >
                  <Settings2 className="h-2.5 w-2.5" />
                  <span>Colunas</span>
                </button>
              )}

              {onOpenDetailedHistory && orderedSnapshots.length >= 2 && (
                <button
                  type="button"
                  onClick={onOpenDetailedHistory}
                  className="inline-flex items-center gap-1 rounded-full px-2 py-0.5 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-white whitespace-nowrap shrink-0"
                >
                  <span>Histórico</span>
                  <ArrowRight className="h-2.5 w-2.5" />
                </button>
              )}
            </div>
          </div>
        )}

        {showSectorColumns && canEditSectorCols && onUpdateSectorCriteria && (
          <div className="mb-4 grid grid-cols-1 gap-3 rounded-xl border border-white/[0.08] bg-[#0B0D11]/80 p-3.5 sm:grid-cols-4">
            <label htmlFor={`${uid}-pos-col`} className="block text-[11px]">
              <span className="font-mono text-[10px] font-semibold text-slate-400">
                POSIÇÃO / GRUPO
              </span>
              <select
                id={`${uid}-pos-col`}
                name="sector-position-col"
                value={criteria.positionColLetter}
                onChange={(e) =>
                  onUpdateSectorCriteria({ ...criteria, positionColLetter: e.target.value })
                }
                className="mt-1 w-full rounded-lg border border-white/15 bg-[#101217] px-2.5 py-1.5 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                {columns.map((c) => (
                  <option key={c.letter} value={c.letter}>
                    {c.letter} · {c.header || '(Sem título)'}
                  </option>
                ))}
              </select>
            </label>

            <label htmlFor={`${uid}-qty-col`} className="block text-[11px]">
              <span className="font-mono text-[10px] font-semibold text-slate-400">
                QUANTIDADE
              </span>
              <select
                id={`${uid}-qty-col`}
                name="sector-quantity-col"
                value={criteria.quantityColLetter}
                onChange={(e) =>
                  onUpdateSectorCriteria({ ...criteria, quantityColLetter: e.target.value })
                }
                className="mt-1 w-full rounded-lg border border-white/15 bg-[#101217] px-2.5 py-1.5 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                {columns.map((c) => (
                  <option key={c.letter} value={c.letter}>
                    {c.letter} · {c.header || '(Sem título)'}
                  </option>
                ))}
              </select>
            </label>

            <label htmlFor={`${uid}-date-col`} className="block text-[11px]">
              <span className="font-mono text-[10px] font-semibold text-slate-400">
                DATA
              </span>
              <select
                id={`${uid}-date-col`}
                name="sector-date-col"
                value={criteria.dateColLetter}
                onChange={(e) =>
                  onUpdateSectorCriteria({ ...criteria, dateColLetter: e.target.value })
                }
                className="mt-1 w-full rounded-lg border border-white/15 bg-[#101217] px-2.5 py-1.5 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                <option value="">Sem coluna de data</option>
                {columns.map((c) => (
                  <option key={c.letter} value={c.letter}>
                    {c.letter} · {c.header || '(Sem título)'}
                  </option>
                ))}
              </select>
            </label>

            <div className="flex items-end pb-1">
              <label
                htmlFor={`${uid}-has-header`}
                className="inline-flex cursor-pointer items-center gap-2 text-xs text-slate-300"
              >
                <input
                  id={`${uid}-has-header`}
                  name="sector-has-header"
                  type="checkbox"
                  checked={criteria.hasHeaderRow}
                  onChange={(e) =>
                    onUpdateSectorCriteria({ ...criteria, hasHeaderRow: e.target.checked })
                  }
                  className="rounded border-white/20 bg-[#101217]"
                />
                Linha 1 é cabeçalho
              </label>
            </div>
          </div>
        )}

        {/* Primary Hero Content:
            When >= 2 snapshots exist, show ONLY the requested 4-item sequence:
            1. Saldo Base de Peças -> 2. Peças Recuperadas -> 3. Novas Peças Adicionadas -> 4. Peças Pendentes Atual (Agora) */}
        {orderedSnapshots.length >= 2 && baselineSnap && effectiveAfterSnap ? (
          <div className="grid grid-cols-2 gap-5 pt-1 lg:grid-cols-4 lg:gap-0 lg:divide-x lg:divide-white/[0.07]">
            {/* 1. Saldo Base de Peças */}
            <div className="lg:pr-6">
              <div className="flex items-center justify-between gap-2 font-mono text-[10px] tracking-wider text-slate-400">
                <span>SALDO BASE DE PEÇAS</span>
                <span className="text-[9.5px] text-slate-500">{firstKpiScopeTag}</span>
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-slate-100 tabular-nums sm:text-[28px]">
                {formatPtBrNumber(summaryStats.totalBase)}
              </div>
              <div className="mt-1 font-mono text-[10px] text-slate-500 tabular-nums">
                {compareScope === 'after_13'
                  ? `Datas > ${cutoffShort} não existiam em ${baseShort}`
                  : `Saldo até ${cutoffShort} (${baseShort})`}
              </div>
            </div>

            {/* 2. Peças Recuperadas */}
            <div
              onMouseEnter={() => setHoveredKpi('recovered')}
              onMouseLeave={() => setHoveredKpi((prev) => (prev === 'recovered' ? null : prev))}
              className="relative cursor-default lg:px-6"
            >
              <div className="font-mono text-[10px] tracking-wider text-emerald-400">
                PEÇAS RECUPERADAS
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-emerald-300 tabular-nums sm:text-[28px]">
                {formatPtBrNumber(summaryStats.totalRecovered)}
              </div>
              <div className="mt-1 font-mono text-[10px] text-slate-500 tabular-nums">
                {compareScope === 'before_and_after'
                  ? `≤${cutoffShort}: ${formatPtBrNumber(summaryStats.recoveredUntil13)} · >${cutoffShort}: ${formatPtBrNumber(summaryStats.recoveredAfter13)}`
                  : compareScope === 'until_13'
                    ? `Recuperado da base ≤ ${cutoffShort}`
                    : `Recuperado das entradas > ${cutoffShort}`}
              </div>

              {hoveredKpi === 'recovered' && (
                <div
                  className="glow-card pointer-events-none absolute left-1/2 top-full z-40 mt-2.5 w-[240px] -translate-x-1/2 rounded-xl border border-white/[0.12] bg-[#0B0E14]/90 px-4 py-3.5 shadow-[0_14px_38px_rgba(0,0,0,0.55)] backdrop-blur-md"
                  style={{ '--beam-speed': '5s' } as React.CSSProperties}
                >
                  <div className="mb-2.5 font-mono text-[13px] font-medium text-emerald-400">
                    PEÇAS RECUPERADAS
                  </div>
                  <div className="space-y-2 font-mono text-[13px] leading-tight">
                    {summaryStats.recoveredBreakdown.map((item) => (
                      <div key={item.code} className="flex items-center justify-between gap-4">
                        <span className="flex items-center gap-2.5 text-slate-300 truncate">
                          <span
                            className="inline-block h-[3.5px] w-3 rounded-full shrink-0"
                            style={{ backgroundColor: item.color }}
                          />
                          <span className="truncate">{item.code}</span>
                        </span>
                        <span className="font-bold text-white tabular-nums">
                          {formatPtBrNumber(item.value)}
                        </span>
                      </div>
                    ))}
                    <div className="flex items-center justify-between gap-4 pt-0.5">
                      <span className="flex items-center gap-2.5 text-slate-300">
                        <span className="inline-block h-[3.5px] w-3 rounded-full bg-emerald-400 shrink-0" />
                        <span>Total</span>
                      </span>
                      <span className="font-bold text-white tabular-nums">
                        {formatPtBrNumber(summaryStats.totalRecovered)}
                      </span>
                    </div>
                  </div>
                </div>
              )}
            </div>

            {/* 3. Novas Peças Adicionadas */}
            <div
              onMouseEnter={() => setHoveredKpi('added')}
              onMouseLeave={() => setHoveredKpi((prev) => (prev === 'added' ? null : prev))}
              className="relative cursor-default lg:px-6"
            >
              <div className="font-mono text-[10px] tracking-wider text-amber-400">
                NOVAS PEÇAS ADICIONADAS
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-amber-300 tabular-nums sm:text-[28px]">
                +{formatPtBrNumber(summaryStats.totalAdded)}
              </div>
              <div className="mt-1 font-mono text-[10px] text-slate-500 tabular-nums">
                {compareScope === 'until_13'
                  ? `Acréscimos em datas ≤ ${cutoffShort}`
                  : isExpedicaoMode
                    ? `Entradas pós-base → ${currShort}: ${formatPtBrNumber(summaryStats.originAfter13Entries)}`
                    : `Entradas 14/11→${currShort}: ${formatPtBrNumber(summaryStats.originAfter13Entries)}`}
              </div>

              {hoveredKpi === 'added' && (
                <div
                  className="glow-card pointer-events-none absolute left-1/2 top-full z-40 mt-2.5 w-[240px] -translate-x-1/2 rounded-xl border border-white/[0.12] bg-[#0B0E14]/90 px-4 py-3.5 shadow-[0_14px_38px_rgba(0,0,0,0.55)] backdrop-blur-md"
                  style={{ '--beam-speed': '5s' } as React.CSSProperties}
                >
                  <div className="mb-2.5 font-mono text-[13px] font-medium text-amber-400">
                    NOVAS PEÇAS ADICIONADAS
                  </div>
                  <div className="space-y-2 font-mono text-[13px] leading-tight">
                    {summaryStats.addedBreakdown.map((item) => (
                      <div key={item.code} className="flex items-center justify-between gap-4">
                        <span className="flex items-center gap-2.5 text-slate-300 truncate">
                          <span
                            className="inline-block h-[3.5px] w-3 rounded-full shrink-0"
                            style={{ backgroundColor: item.color }}
                          />
                          <span className="truncate">{item.code}</span>
                        </span>
                        <span className="font-bold text-white tabular-nums">
                          {formatPtBrNumber(item.value)}
                        </span>
                      </div>
                    ))}
                    <div className="flex items-center justify-between gap-4 pt-0.5">
                      <span className="flex items-center gap-2.5 text-slate-300">
                        <span className="inline-block h-[3.5px] w-3 rounded-full bg-amber-400 shrink-0" />
                        <span>Total</span>
                      </span>
                      <span className="font-bold text-white tabular-nums">
                        {formatPtBrNumber(summaryStats.totalAdded)}
                      </span>
                    </div>
                  </div>
                </div>
              )}
            </div>

            {/* 4. Peças Pendentes Atual (Agora) */}
            <div className="lg:pl-6">
              <div
                className="flex items-center justify-between gap-2 font-mono text-[10px] tracking-wider"
                style={{ color: accentSoftHex }}
              >
                <span>PEÇAS PENDENTES ATUAL (AGORA)</span>
                <span className="text-[9.5px] text-slate-500">{pendingKpiScopeTag}</span>
              </div>
              <div className="mt-1.5 font-mono text-2xl font-bold tracking-tight text-white tabular-nums sm:text-[28px]">
                {formatPtBrNumber(summaryStats.totalAfter)}
              </div>
              <div className="mt-1 font-mono text-[10px] text-slate-500 tabular-nums">
                {compareScope === 'before_and_after'
                  ? `≤${cutoffShort}: ${formatPtBrNumber(summaryStats.afterUntil13)} · >${cutoffShort}: ${formatPtBrNumber(summaryStats.afterAfter13)}`
                  : compareScope === 'until_13'
                    ? `Restante da base ≤ ${cutoffShort} em ${currShort}`
                    : `Restante das entradas > ${cutoffShort} em ${currShort}`}
              </div>
            </div>
          </div>
        ) : (
          <>
            <div className="flex flex-wrap items-center justify-between gap-6">
              <div className="font-mono text-4xl font-bold tracking-tight text-white tabular-nums">
                {formatPtBrNumber(grandTotalQty)}
              </div>

              <div
                className={`grid ${isSectorMode || isSorterMode ? 'grid-cols-1' : 'grid-cols-3'} gap-6 border-t border-white/[0.08] pt-4 sm:border-t-0 sm:border-l sm:pt-0 sm:pl-6`}
              >
                {isSectorMode ? (
                  <div className="min-w-[110px]">
                    <div className="flex items-center gap-1.5 font-mono text-[11px] text-slate-400">
                      <span
                        className="inline-block h-2 w-2 rounded-full"
                        style={{ backgroundColor: accentHex }}
                      />
                      <span>{sectorLabelUpper}</span>
                    </div>
                    <div className="mt-1 font-mono text-lg font-semibold text-white tabular-nums">
                      {formatPtBrNumber(grandTotalQty)}
                    </div>
                    <div className="font-mono text-[10px] text-slate-500 tabular-nums">
                      {locationCards.length} {locationCards.length === 1 ? 'posição' : 'posições'}
                    </div>
                  </div>
                ) : (
                  (isSorterMode ? (['SORTER'] as TransientFamily[]) : FAMILIES).map((fam) => {
                    const val = familyTotals[fam];
                    const share = grandTotalQty > 0 ? (val / grandTotalQty) * 100 : 0;
                    return (
                      <div key={fam} className="min-w-[84px]">
                        <div className="flex items-center gap-1.5 font-mono text-[11px] text-slate-400">
                          <span
                            className="inline-block h-2 w-2 rounded-full"
                            style={{ backgroundColor: FAMILY_COLORS[fam] }}
                          />
                          <span>{fam === 'SORTER' ? 'COLUNA C VAZIA' : fam}</span>
                        </div>
                        <div className="mt-1 font-mono text-lg font-semibold text-white tabular-nums">
                          {formatPtBrNumber(val)}
                        </div>
                        <div className="font-mono text-[10px] text-slate-500 tabular-nums">
                          {share.toFixed(1)}%
                        </div>
                      </div>
                    );
                  })
                )}
              </div>
            </div>

            {orderedSnapshots.length === 1 && (
              <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-white/[0.08] pt-3 text-xs text-slate-400">
                <span>
                  Base Inicial ({baseShort}) gravada. Anexe a planilha atualizada para exibir recuperações e novas entradas.
                </span>
                {!readOnly && onRequestUpload && (
                  <button
                    type="button"
                    onClick={onRequestUpload}
                    className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-white/[0.06] px-3 py-1 font-mono text-[11px] font-medium text-white hover:bg-white/[0.12] whitespace-nowrap shrink-0"
                  >
                    <Upload className="h-3 w-3" />
                    Anexar atualização
                  </button>
                )}
              </div>
            )}
          </>
        )}
      </div>

      {/* Minimalist 3-Tier Time Alert Strip (PRAZOS) */}
      <section aria-label="Alertas de prazo" className="space-y-2.5">
        <div className="flex items-center justify-between px-1">
          <h2 className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-400">
            PRAZOS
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

        <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
          {ACTIVE_TIME_ALERT_ORDER.map((tierKey) => {
            const meta = TIME_ALERT_TIER_META[tierKey];
            const stats =
              tierKey === 'decision_48h'
                ? deadlineTiers.decision48h
                : tierKey === 'critical_7d'
                  ? deadlineTiers.critical7d
                  : deadlineTiers.adjustableOver7d;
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
                  {formatPtBrNumber(stats.qty)}
                </div>

                <div className="mt-2 flex items-center justify-between gap-2 border-t border-white/[0.06] pt-2 font-mono text-[10.5px] text-slate-400 tabular-nums">
                  <span className="truncate">
                    Posições:{' '}
                    <strong className="text-slate-200">
                      {formatPtBrNumber(stats.locationsCount)}
                    </strong>
                  </span>
                  <span className="truncate">
                    {stats.sharePct.toLocaleString('pt-BR', {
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

      {tierFilteredActiveRecords.length === 0 ? (
        <div className="rounded-2xl border border-amber-500/30 bg-amber-500/10 p-6 text-xs text-amber-200 backdrop-blur-md">
          {selectedTier !== 'ALL' && scopedActiveRecords.length > 0 ? (
            <>
              Nenhum registro pendente encontrado no prazo{' '}
              <span className="font-mono font-semibold">
                {TIME_ALERT_TIER_META[selectedTier].badgeLabel}
              </span>
              .
            </>
          ) : compareScope !== 'before_and_after' && activeExtraction.records.length > 0 ? (
            <>
              Nenhum registro pendente encontrado no recorte{' '}
              <span className="font-mono font-semibold">
                {compareScope === 'until_13' ? `Até ${cutoffShort}` : `Após ${cutoffShort}`}
              </span>
              .
            </>
          ) : isRecebimentoMode ? (
            <>
              Nenhum registro encontrado para os filtros aplicados ou para as posições de{' '}
              <span className="font-mono font-semibold">RECEBIMENTO</span> (
              <span className="font-mono">
                NUMEROS (1-1000), AJUSTEREC, AJUSTESTR, CQ, DEVO, HIGHTIMEPICK, HIGHTIMEREIT, IMPAJUSTE, IMPORTED, IMPPREARM, MESAPROC, PREARM e STRC
              </span>
              ) na coluna{' '}
              <span className="font-mono font-semibold">{criteria.positionColLetter}</span>.
            </>
          ) : isExpedicaoMode ? (
            <>
              Nenhum registro encontrado na coluna{' '}
              <span className="font-mono font-semibold">{criteria.positionColLetter}</span> para os filtros aplicados. Use o botão <span className="font-mono font-semibold">Colunas</span> acima caso deseje ajustar a coluna de posição ou quantidade.
            </>
          ) : isSorterMode ? (
            <>
              Nenhum registro encontrado para os filtros aplicados ou para linhas com a{' '}
              <span className="font-mono font-semibold">Coluna {criteria.positionColLetter} vazia</span>.
            </>
          ) : (
            <>
              Nenhum registro encontrado para os filtros aplicados ou para as posições{' '}
              <span className="font-mono font-semibold">PICSHORT</span>,{' '}
              <span className="font-mono font-semibold">SUBIDA</span> e{' '}
              <span className="font-mono font-semibold">RUA</span> na coluna{' '}
              <span className="font-mono font-semibold">{criteria.positionColLetter}</span>.
            </>
          )}
        </div>
      ) : (
        /* Main 2-Column Split: LOCAIS ACOMPANHADOS (Left) + Comparativo por data (Right) */
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 lg:items-stretch">
          {/* Left Column: LOCAIS ACOMPANHADOS */}
          <div className="flex flex-col lg:col-span-4">
            <div className="flex h-5 items-center px-1">
              <div
                className="font-mono text-xs font-semibold tracking-wider"
                style={{ color: accentSoftHex }}
              >
                LOCAIS ACOMPANHADOS
              </div>
            </div>

            <div className="mt-3 flex flex-1 flex-col gap-3">
              {locationCards.map((loc, idx) => {
                const isHighlighted = highlightedCode === loc.code;
                const sparkPath = buildStepSparklinePath(loc.series, 260, 34);
                const sharePct = grandTotalQty > 0 ? (loc.totalQty / grandTotalQty) * 100 : 0;
                return (
                  <div
                    key={loc.code}
                    onClick={() =>
                      setHighlightedCode((prev) => (prev === loc.code ? null : loc.code))
                    }
                    role="button"
                    tabIndex={0}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') {
                        e.preventDefault();
                        setHighlightedCode((prev) => (prev === loc.code ? null : loc.code));
                      }
                    }}
                    style={{ '--beam-delay': `${-(idx * 1.1)}s`, '--beam-speed': '7.5s' } as React.CSSProperties}
                    className={`glow-card group flex flex-1 cursor-pointer flex-col justify-between rounded-2xl border px-4 py-3.5 backdrop-blur-md transition-colors ${
                      isHighlighted
                        ? 'border-[#DFC48F]/60 bg-[#141822]/85'
                        : 'border-white/[0.08] bg-[#101217]/55 hover:border-[#DFC48F]/30'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-3">
                      <div className="flex items-center gap-2.5 min-w-0">
                        <span
                          className="h-2.5 w-2.5 rounded-full shrink-0"
                          style={{ backgroundColor: loc.color }}
                        />
                        <span className="truncate font-mono text-xs font-semibold tracking-wide text-slate-100">
                          {loc.code}
                        </span>
                      </div>

                      <div className="flex items-center gap-2.5 shrink-0">
                        <div className="text-right">
                          <div className="font-mono text-lg font-bold leading-none text-white tabular-nums">
                            {formatPtBrNumber(loc.totalQty)}
                          </div>
                          <div className="mt-1 font-mono text-[10px] font-medium text-slate-400 tabular-nums">
                            {sharePct.toLocaleString('pt-BR', {
                              minimumFractionDigits: 1,
                              maximumFractionDigits: 1,
                            })}
                            %
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setAuditDateFilter('ALL');
                            setAuditUserFilter('ALL');
                            setAuditSearch('');
                            setExpandedAuditUsers({});
                            setAuditLocation(loc);
                          }}
                          title="Ver ranking de usuários, ILPNs e detalhamento"
                          className="rounded-md p-1 text-slate-400 opacity-75 transition-opacity hover:bg-white/10 hover:text-white group-hover:opacity-100"
                        >
                          <Eye className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </div>

                    <div className="mt-3">
                      <svg
                        viewBox="0 0 260 34"
                        preserveAspectRatio="none"
                        className="h-8 w-full overflow-visible"
                        aria-hidden="true"
                      >
                        <path
                          d={sparkPath}
                          fill="none"
                          stroke={loc.color}
                          strokeWidth={1.75}
                          strokeLinejoin="round"
                        />
                      </svg>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Right Column: Comparativo por data */}
          <div className="flex flex-col lg:col-span-8">
            <div className="flex h-5 items-center px-1">
              <div
                className="font-mono text-xs font-semibold tracking-wider"
                style={{ color: accentSoftHex }}
              >
                COMPARATIVO POR DATA
              </div>
            </div>

            <div className="mt-3 flex-1">
              <StackedTrendChart
                buckets={dailyBuckets}
                weeklyBuckets={weeklyBuckets}
                locations={locationSeries}
                highlightedCode={highlightedCode}
                onSelectLocation={setHighlightedCode}
                accentHex={accentHex}
                accentSoftHex={accentSoftHex}
                hideTitle
              />
            </div>
          </div>
        </div>
      )}

      {/* PICKING: Ranking de Usuários por ILPN (Coluna E) na Visão Geral */}
      {isPickingUserRankingEnabled && tierFilteredActiveRecords.length > 0 && (
        <section
          aria-label="Ranking de usuários por ILPN"
          className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-delay': '-2s', '--beam-speed': '8s' } as React.CSSProperties}
        >
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.07] pb-4">
            <div className="flex items-center gap-2.5 min-w-0">
              <div
                className="flex h-8 w-8 items-center justify-center rounded-lg border border-white/10 bg-white/[0.04] shrink-0"
                style={{ color: accentSoftHex }}
              >
                <Trophy className="h-4 w-4" />
              </div>
              <div className="min-w-0">
                <h2
                  className="font-mono text-xs font-semibold tracking-wider"
                  style={{ color: accentSoftHex }}
                >
                  RANKING DE USUÁRIOS · ILPN
                </h2>
                <div className="mt-0.5 flex flex-wrap items-center gap-2 font-mono text-[10.5px] text-slate-400 tabular-nums">
                  <span>
                    Usuários:{' '}
                    <strong className="text-slate-100">
                      {formatPtBrNumber(overviewUserRanking.totalUsers)}
                    </strong>
                  </span>
                  <span className="text-slate-600">·</span>
                  <span>
                    ILPNs:{' '}
                    <strong className="text-sky-300">
                      {formatPtBrNumber(overviewUserRanking.totalUniqueIlpns)}
                    </strong>
                  </span>
                  <span className="text-slate-600">·</span>
                  <span>
                    Qtd:{' '}
                    <strong className="text-white">
                      {formatPtBrNumber(overviewUserRanking.totalRankedQty)}
                    </strong>
                  </span>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <select
                aria-label="Filtrar ranking por local"
                value={overviewUserLocationFilter}
                onChange={(e) => {
                  setOverviewUserLocationFilter(e.target.value);
                  setExpandedOverviewUsers({});
                }}
                className="h-8 rounded-lg border border-white/10 bg-[#0B0D11]/90 px-2.5 font-mono text-[11px] text-slate-200 focus:border-white/30 focus:outline-none"
              >
                <option value="ALL">Todos os locais ({locationCards.length})</option>
                {locationCards.map((loc) => (
                  <option key={loc.code} value={loc.code}>
                    {loc.code}
                  </option>
                ))}
              </select>

              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                <input
                  type="text"
                  value={overviewUserSearch}
                  onChange={(e) => setOverviewUserSearch(e.target.value)}
                  placeholder="Usuário ou ILPN..."
                  className="h-8 w-44 rounded-lg border border-white/10 bg-[#0B0D11]/90 pl-8 pr-7 font-mono text-[11px] text-slate-100 placeholder:text-slate-500 focus:border-white/30 focus:outline-none sm:w-52"
                />
                {overviewUserSearch && (
                  <button
                    type="button"
                    onClick={() => setOverviewUserSearch('')}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-500 hover:text-slate-200"
                    aria-label="Limpar busca"
                  >
                    <X className="h-3 w-3" />
                  </button>
                )}
              </div>

              <button
                type="button"
                disabled={isExportingUserRankExcel || overviewUserScopedRecords.length === 0}
                onClick={() => void handleExportOverviewUserRanking()}
                className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-emerald-500/35 bg-emerald-500/15 px-3 font-mono text-[11px] font-semibold text-emerald-200 transition-colors hover:bg-emerald-500/25 disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5" />
                {isExportingUserRankExcel ? 'Exportando...' : 'Exportar Excel'}
              </button>
            </div>
          </div>

          {!overviewUserRanking.hasUserData ? (
            <div className="mt-4 flex flex-wrap items-center justify-between gap-3 rounded-xl border border-white/[0.07] bg-[#0B0D11]/60 px-4 py-3 text-xs text-slate-400">
              <div className="flex items-center gap-2.5">
                <Users className="h-4 w-4 text-slate-500 shrink-0" />
                <span>
                  Nenhum usuário encontrado na planilha atual. Reanexe a planilha de PICKING com a coluna de usuário para exibir o ranking.
                </span>
              </div>
              {!readOnly && onRequestUpload && (
                <button
                  type="button"
                  onClick={onRequestUpload}
                  className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-white/[0.06] px-3 py-1 font-mono text-[11px] font-medium text-white hover:bg-white/[0.12] whitespace-nowrap shrink-0"
                >
                  <Upload className="h-3 w-3" />
                  Reanexar planilha
                </button>
              )}
            </div>
          ) : filteredOverviewRanking.length === 0 ? (
            <div className="mt-4 rounded-xl border border-white/[0.06] bg-[#0B0D11]/50 px-4 py-6 text-center font-mono text-xs text-slate-500">
              Nenhum usuário ou ILPN encontrado para &ldquo;{overviewUserSearch}&rdquo;.
            </div>
          ) : (
            <div className="mt-4 overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-white/10 font-mono text-[10.5px] uppercase tracking-wider text-slate-400">
                    <th className="py-2 pr-3 w-12">Rank</th>
                    <th className="py-2 px-3">Usuário</th>
                    <th className="py-2 px-3 text-right">ILPNs</th>
                    <th className="py-2 px-3 text-right">Quantidade</th>
                    <th className="py-2 px-3">Locais</th>
                    <th className="py-2 px-3">Datas</th>
                    <th className="py-2 pl-3 text-right w-20">Ações</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-white/[0.06]">
                  {(() => {
                    const maxIlpns = Math.max(1, filteredOverviewRanking[0]?.ilpnCount || 1);
                    const searchUpper = overviewUserSearch.trim().toUpperCase();
                    return filteredOverviewRanking.slice(0, 80).map((entry) => {
                      const isExpanded = Boolean(expandedOverviewUsers[entry.user]);
                      const barPct = Math.max(4, Math.round((entry.ilpnCount / maxIlpns) * 100));
                      const medalClass =
                        entry.rank === 1
                          ? 'border-amber-400/50 bg-amber-400/15 text-amber-300'
                          : entry.rank === 2
                            ? 'border-slate-300/40 bg-slate-300/15 text-slate-200'
                            : entry.rank === 3
                              ? 'border-orange-400/45 bg-orange-400/15 text-orange-300'
                              : 'border-white/10 bg-white/[0.04] text-slate-400';

                      const visibleItems = searchUpper
                        ? entry.items.filter(
                            (it) =>
                              entry.user.toUpperCase().includes(searchUpper) ||
                              it.ilpn.toUpperCase().includes(searchUpper) ||
                              it.location.toUpperCase().includes(searchUpper) ||
                              it.dateLabel.toUpperCase().includes(searchUpper)
                          )
                        : entry.items;

                      return (
                        <React.Fragment key={entry.user}>
                          <tr
                            onClick={() =>
                              setExpandedOverviewUsers((prev) => ({
                                ...prev,
                                [entry.user]: !prev[entry.user],
                              }))
                            }
                            className={`cursor-pointer transition-colors ${
                              isExpanded ? 'bg-white/[0.05]' : 'hover:bg-white/[0.03]'
                            }`}
                          >
                            <td className="py-2.5 pr-3">
                              <span
                                className={`inline-flex h-6 min-w-[28px] items-center justify-center rounded-md border px-1.5 font-mono text-[11px] font-bold tabular-nums ${medalClass}`}
                              >
                                #{entry.rank}
                              </span>
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="flex items-center gap-2">
                                {isExpanded ? (
                                  <ChevronDown className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                                ) : (
                                  <ChevronRight className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                                )}
                                <User className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                                <span className="font-mono font-semibold text-white">
                                  {entry.user}
                                </span>
                              </div>
                            </td>
                            <td className="py-2.5 px-3 text-right">
                              <div className="inline-flex flex-col items-end gap-1 min-w-[96px]">
                                <div className="font-mono font-bold text-sky-300 tabular-nums">
                                  {formatPtBrNumber(entry.ilpnCount)}{' '}
                                  <span className="text-[10px] font-normal text-slate-500">
                                    ({entry.ilpnSharePct.toFixed(1)}%)
                                  </span>
                                </div>
                                <div className="h-1 w-24 overflow-hidden rounded-full bg-white/[0.07]">
                                  <div
                                    className="h-full rounded-full"
                                    style={{
                                      width: `${barPct}%`,
                                      backgroundColor: accentHex,
                                    }}
                                  />
                                </div>
                              </div>
                            </td>
                            <td className="py-2.5 px-3 text-right font-mono font-semibold text-white tabular-nums">
                              {formatPtBrNumber(entry.totalQty)}
                              <div className="text-[10px] font-normal text-slate-500">
                                {entry.qtySharePct.toFixed(1)}%
                              </div>
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="flex flex-wrap gap-1 max-w-[260px]">
                                {entry.locationCounts.slice(0, 4).map((lc) => (
                                  <span
                                    key={lc.code}
                                    className="rounded border border-white/10 bg-white/[0.04] px-1.5 py-0.5 font-mono text-[10px] text-slate-300 tabular-nums"
                                  >
                                    {lc.code} ({lc.ilpnCount})
                                  </span>
                                ))}
                                {entry.locationCounts.length > 4 && (
                                  <span className="font-mono text-[10px] text-slate-500">
                                    +{entry.locationCounts.length - 4}
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="py-2.5 px-3 font-mono text-[11px] text-slate-300 tabular-nums">
                              {entry.dates.slice(0, 3).join(', ')}
                              {entry.dates.length > 3 && (
                                <span className="text-slate-500"> +{entry.dates.length - 3}</span>
                              )}
                            </td>
                            <td
                              className="py-2.5 pl-3 text-right"
                              onClick={(e) => e.stopPropagation()}
                            >
                              <button
                                type="button"
                                disabled={isExportingUserRankExcel}
                                onClick={() => void handleExportOverviewUserRanking(entry.user)}
                                title={`Exportar ILPNs de ${entry.user} para Excel`}
                                className="inline-flex h-7 w-7 items-center justify-center rounded-md border border-white/10 bg-white/[0.04] text-slate-300 transition-colors hover:border-emerald-400/40 hover:bg-emerald-500/15 hover:text-emerald-200 disabled:opacity-40"
                              >
                                <Download className="h-3.5 w-3.5" />
                              </button>
                            </td>
                          </tr>

                          {isExpanded && (
                            <tr className="bg-[#0B0D11]/85">
                              <td colSpan={7} className="px-4 py-3">
                                <div className="overflow-x-auto rounded-xl border border-white/[0.08] bg-[#101217]/90">
                                  <table className="w-full border-collapse text-left font-mono text-[11px]">
                                    <thead>
                                      <tr className="border-b border-white/[0.08] bg-white/[0.02] text-[10px] uppercase tracking-wider text-slate-400">
                                        <th className="py-2 px-3">ILPN</th>
                                        <th className="py-2 px-3">Local</th>
                                        <th className="py-2 px-3">Posição</th>
                                        <th className="py-2 px-3">PLT</th>
                                        <th className="py-2 px-3">Data</th>
                                        <th className="py-2 px-3 text-right">Quantidade</th>
                                      </tr>
                                    </thead>
                                    <tbody className="divide-y divide-white/[0.05]">
                                      {visibleItems.slice(0, 150).map((it, itemIdx) => (
                                        <tr
                                          key={`${entry.user}-${it.ilpn}-${it.location}-${it.dateKey}-${itemIdx}`}
                                          className="hover:bg-white/[0.03]"
                                        >
                                          <td className="py-1.5 px-3 font-semibold text-sky-200">
                                            {it.ilpn}
                                          </td>
                                          <td className="py-1.5 px-3 text-slate-200">
                                            {it.location}
                                          </td>
                                          <td className="py-1.5 px-3 text-slate-400">
                                            {it.rawPosition}
                                          </td>
                                          <td className="py-1.5 px-3 text-cyan-200/90">
                                            {it.plt || <span className="text-slate-600">—</span>}
                                          </td>
                                          <td className="py-1.5 px-3 text-slate-300 tabular-nums">
                                            {it.dateLabel}
                                          </td>
                                          <td className="py-1.5 px-3 text-right font-semibold text-white tabular-nums">
                                            {formatPtBrNumber(it.quantity)}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                  {visibleItems.length > 150 && (
                                    <div className="border-t border-white/[0.06] px-3 py-2 text-center text-[10.5px] text-slate-500">
                                      Exibindo 150 de {formatPtBrNumber(visibleItems.length)} ILPNs. Exporte para Excel para ver a lista completa.
                                    </div>
                                  )}
                                </div>
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    });
                  })()}
                </tbody>
              </table>
              {filteredOverviewRanking.length > 80 && (
                <p className="mt-3 text-center font-mono text-[11px] text-slate-500">
                  Exibindo os primeiros 80 usuários de {formatPtBrNumber(filteredOverviewRanking.length)}. Use a busca ou exporte para Excel.
                </p>
              )}
            </div>
          )}
        </section>
      )}

      {/* Raw Excel Rows Audit Modal/Drawer */}
      {auditLocation &&
        (() => {
          const NO_C1_HISTORY_LABEL = 'Sem histórico C1-';
          const resolveAuditCutoffIso = (dateKey?: string, isCalendarDate?: boolean): string => {
            if (isCalendarDate && dateKey) {
              const isoMatch = dateKey.trim().match(/^(\d{4}-\d{2}-\d{2})/);
              if (isoMatch) return isoMatch[1];
            }
            return c1KardexData.previousFileDateIso;
          };
          const findLatestAuditOrigin = <T extends { reportDateIso: string }>(
            entries: T[] | undefined,
            cutoffIso: string
          ): T | undefined => {
            if (!entries || entries.length === 0) return undefined;
            if (!cutoffIso) return entries[0];
            return entries.find(
              (entry) => Boolean(entry.reportDateIso) && entry.reportDateIso <= cutoffIso
            );
          };
          const resolveAuditRecordKardex = (rec: TransientRecord) => {
            const cutoffIso = resolveAuditCutoffIso(rec.dateKey, rec.isCalendarDate);
            const cleanIlpn = rec.ilpn ? rec.ilpn.trim().toUpperCase() : '';
            const cleanPlt = rec.plt ? rec.plt.trim().toUpperCase() : '';
            const ilpnHist = cleanIlpn
              ? findLatestAuditOrigin(c1KardexData.byIlpn.get(cleanIlpn), cutoffIso)
              : undefined;
            const resolvedPlt = cleanPlt || ilpnHist?.plt || '';
            const pltHist = resolvedPlt
              ? findLatestAuditOrigin(c1KardexData.byPlt.get(resolvedPlt.trim().toUpperCase()), cutoffIso)
              : undefined;
            return {
              ilpn: rec.ilpn?.trim() || '',
              plt: resolvedPlt,
              origin: ilpnHist || pltHist,
            };
          };

          const totalFilteredQty = filteredAuditRecords.reduce(
            (sum, rec) => sum + (Number.isFinite(rec.quantity) ? rec.quantity : 0),
            0
          );
          const distinctFilteredIlpns = new Set(
            filteredAuditRecords
              .map((r) => (r.ilpn || '').trim().toUpperCase())
              .filter(Boolean)
          ).size;

          return (
            <div
              className="fixed inset-0 z-50 flex justify-end bg-black/60 backdrop-blur-[2px]"
              onClick={() => setAuditLocation(null)}
            >
              <div
                className={`flex h-full w-full flex-col border-l border-white/10 bg-[#101217] text-slate-100 shadow-2xl ${
                  isPickingC1KardexEnabled || isPickingUserRankingEnabled
                    ? 'max-w-6xl'
                    : 'max-w-2xl'
                }`}
                onClick={(e) => e.stopPropagation()}
              >
                <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/10 px-6 py-4">
                  <div>
                    <p className="font-mono text-[11px] text-slate-400">
                      Registros Originais · Grupo {auditLocation.family} ·{' '}
                      <span className="text-sky-300 tabular-nums">
                        {formatPtBrNumber(distinctFilteredIlpns)} ILPNs
                      </span>{' '}
                      ·{' '}
                      <span className="text-white tabular-nums">
                        {formatPtBrNumber(totalFilteredQty)} un
                      </span>
                    </p>
                    <h3 className="mt-0.5 flex items-center gap-2 font-mono text-lg font-semibold text-white">
                      <span
                        className="inline-block h-2.5 w-2.5 rounded-full"
                        style={{ backgroundColor: auditLocation.color }}
                      />
                      {auditLocation.code}
                    </h3>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    {isPickingUserRankingEnabled && auditUserRanking.hasUserData && (
                      <select
                        aria-label="Filtrar por usuário"
                        value={auditUserFilter}
                        onChange={(e) => setAuditUserFilter(e.target.value)}
                        className="h-9 max-w-[230px] rounded-lg border border-white/10 bg-[#0B0D11] px-2.5 font-mono text-xs text-slate-100 focus:border-white/30 focus:outline-none"
                      >
                        <option value="ALL">
                          Todos os usuários ({auditUserRanking.totalUsers})
                        </option>
                        {auditUserRanking.ranking.map((u) => (
                          <option key={u.user} value={u.user}>
                            #{u.rank} {u.user} ({u.ilpnCount} ILPNs)
                          </option>
                        ))}
                      </select>
                    )}

                    <DateMultiPicker
                      mode="single"
                      align="right"
                      allLabel={`Todas (${days.length})`}
                      availableDays={days}
                      selectedDateKeys={auditDateFilter === 'ALL' ? [] : [auditDateFilter]}
                      onChange={(keys) => {
                        setAuditDateFilter(keys[0] || 'ALL');
                        setAuditUserFilter('ALL');
                      }}
                      accentHex={accentHex}
                    />

                    {isPickingUserRankingEnabled && (
                      <button
                        type="button"
                        disabled={isExportingAuditExcel || filteredAuditRecords.length === 0}
                        onClick={() => void handleExportAuditLocationExcel()}
                        className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-emerald-500/35 bg-emerald-500/15 px-3 font-mono text-xs font-semibold text-emerald-200 transition-colors hover:bg-emerald-500/25 disabled:cursor-not-allowed disabled:opacity-45 whitespace-nowrap shrink-0"
                      >
                        <Download className="h-3.5 w-3.5" />
                        {isExportingAuditExcel ? 'Exportando...' : 'Exportar Excel'}
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={() => setAuditLocation(null)}
                      className="flex h-9 w-9 items-center justify-center rounded-lg border border-white/10 text-slate-400 hover:bg-white/10 hover:text-white"
                    >
                      <X className="h-4 w-4" />
                    </button>
                  </div>
                </div>

                <div className="flex-1 overflow-auto p-6 space-y-5">
                  {/* Ranking de Usuários para este Local (ILPN Col. E) */}
                  {isPickingUserRankingEnabled && (
                    <div className="rounded-xl border border-white/[0.08] bg-[#0B0D11]/75 p-4">
                      <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-white/[0.06]">
                        <div className="flex items-center gap-2 font-mono text-[11px] font-semibold tracking-wider text-slate-200">
                          <Trophy className="h-3.5 w-3.5" style={{ color: accentSoftHex }} />
                          <span>RANKING DE USUÁRIOS · {auditLocation.code}</span>
                          {auditUserRanking.hasUserData && (
                            <span className="rounded border border-white/10 bg-white/[0.05] px-1.5 py-0.5 text-[10px] text-slate-300 tabular-nums">
                              {auditUserRanking.totalUsers} usuários ·{' '}
                              {formatPtBrNumber(auditUserRanking.totalUniqueIlpns)} ILPNs
                            </span>
                          )}
                        </div>

                        {auditUserFilter !== 'ALL' && (
                          <button
                            type="button"
                            onClick={() => setAuditUserFilter('ALL')}
                            className="inline-flex items-center gap-1 rounded-full border border-sky-400/30 bg-sky-500/15 px-2.5 py-0.5 font-mono text-[10px] text-sky-200 hover:bg-sky-500/25"
                          >
                            <X className="h-2.5 w-2.5" />
                            Usuário: {auditUserFilter}
                          </button>
                        )}
                      </div>

                      {!auditUserRanking.hasUserData ? (
                        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-400">
                          <span>
                            Coluna de usuário não encontrada neste arquivo. Reanexe a planilha de PICKING para ver o ranking de usuários em {auditLocation.code}.
                          </span>
                          {!readOnly && onRequestUpload && (
                            <button
                              type="button"
                              onClick={() => {
                                setAuditLocation(null);
                                onRequestUpload();
                              }}
                              className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-white/[0.06] px-2.5 py-1 font-mono text-[10.5px] font-medium text-white hover:bg-white/[0.12]"
                            >
                              <Upload className="h-3 w-3" />
                              Reanexar planilha
                            </button>
                          )}
                        </div>
                      ) : (
                        <div className="mt-3 max-h-64 overflow-y-auto pr-1 space-y-1.5">
                          {auditUserRanking.ranking.map((u) => {
                            const isFiltered =
                              auditUserFilter !== 'ALL' &&
                              auditUserFilter.trim().toUpperCase() === u.user.trim().toUpperCase();
                            const isExpanded = Boolean(expandedAuditUsers[u.user]);
                            const badgeCls =
                              u.rank === 1
                                ? 'border-amber-400/50 bg-amber-400/15 text-amber-300'
                                : u.rank === 2
                                  ? 'border-slate-300/40 bg-slate-300/15 text-slate-200'
                                  : u.rank === 3
                                    ? 'border-orange-400/45 bg-orange-400/15 text-orange-300'
                                    : 'border-white/10 bg-white/[0.04] text-slate-400';

                            return (
                              <div
                                key={u.user}
                                className={`rounded-lg border transition-colors ${
                                  isFiltered
                                    ? 'border-sky-400/45 bg-sky-500/[0.08]'
                                    : 'border-white/[0.06] bg-[#101217]/80'
                                }`}
                              >
                                <div
                                  onClick={() =>
                                    setExpandedAuditUsers((prev) => ({
                                      ...prev,
                                      [u.user]: !prev[u.user],
                                    }))
                                  }
                                  className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 cursor-pointer hover:bg-white/[0.03]"
                                >
                                  <div className="flex items-center gap-2 min-w-0">
                                    {isExpanded ? (
                                      <ChevronDown className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                                    ) : (
                                      <ChevronRight className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                                    )}
                                    <span
                                      className={`inline-flex h-5 min-w-[26px] items-center justify-center rounded border px-1 font-mono text-[10px] font-bold tabular-nums ${badgeCls}`}
                                    >
                                      #{u.rank}
                                    </span>
                                    <span className="truncate font-mono text-xs font-semibold text-white">
                                      {u.user}
                                    </span>
                                  </div>

                                  <div className="flex flex-wrap items-center gap-3 font-mono text-[11px] tabular-nums">
                                    <span className="text-sky-300 font-semibold">
                                      {formatPtBrNumber(u.ilpnCount)} ILPNs
                                    </span>
                                    <span className="text-white font-semibold">
                                      {formatPtBrNumber(u.totalQty)} un
                                    </span>
                                    <span className="hidden sm:inline text-[10.5px] text-slate-400">
                                      {u.dates.slice(0, 2).join(', ')}
                                      {u.dates.length > 2 ? ` +${u.dates.length - 2}` : ''}
                                    </span>
                                    <button
                                      type="button"
                                      onClick={(e) => {
                                        e.stopPropagation();
                                        setAuditUserFilter((prev) =>
                                          prev.trim().toUpperCase() === u.user.trim().toUpperCase()
                                            ? 'ALL'
                                            : u.user
                                        );
                                      }}
                                      className={`rounded-md border px-2 py-0.5 text-[10px] font-semibold transition-colors ${
                                        isFiltered
                                          ? 'border-sky-400/50 bg-sky-500/25 text-sky-100'
                                          : 'border-white/10 bg-white/[0.05] text-slate-300 hover:border-white/25 hover:text-white'
                                      }`}
                                    >
                                      {isFiltered ? 'Filtrado' : 'Filtrar'}
                                    </button>
                                  </div>
                                </div>

                                {isExpanded && (
                                  <div className="border-t border-white/[0.06] bg-[#090B0F] px-3 py-2 overflow-x-auto">
                                    <table className="w-full border-collapse text-left font-mono text-[11px]">
                                      <thead>
                                        <tr className="border-b border-white/[0.07] text-[10px] text-slate-500">
                                          <th className="py-1 pr-3">ILPN</th>
                                          <th className="py-1 px-3">Posição</th>
                                          <th className="py-1 px-3">Data</th>
                                          <th className="py-1 pl-3 text-right">Qtd</th>
                                        </tr>
                                      </thead>
                                      <tbody className="divide-y divide-white/[0.04]">
                                        {u.items.slice(0, 100).map((it, idx) => (
                                          <tr key={`${u.user}-${it.ilpn}-${it.dateKey}-${idx}`}>
                                            <td className="py-1 pr-3 font-semibold text-sky-200">
                                              {it.ilpn}
                                            </td>
                                            <td className="py-1 px-3 text-slate-300">
                                              {it.rawPosition}
                                            </td>
                                            <td className="py-1 px-3 text-slate-400 tabular-nums">
                                              {it.dateLabel}
                                            </td>
                                            <td className="py-1 pl-3 text-right font-semibold text-white tabular-nums">
                                              {formatPtBrNumber(it.quantity)}
                                            </td>
                                          </tr>
                                        ))}
                                      </tbody>
                                    </table>
                                    {u.items.length > 100 && (
                                      <p className="mt-1.5 text-center font-mono text-[10px] text-slate-500">
                                        +{u.items.length - 100} ILPNs (exporte para Excel para ver todas).
                                      </p>
                                    )}
                                  </div>
                                )}
                              </div>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  )}

                  {/* Quick filter bar for records table */}
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="relative flex-1 min-w-[200px] max-w-sm">
                      <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                      <input
                        type="text"
                        value={auditSearch}
                        onChange={(e) => setAuditSearch(e.target.value)}
                        placeholder="Buscar usuário, ILPN, PLT, posição ou data..."
                        className="h-8 w-full rounded-lg border border-white/10 bg-[#0B0D11] pl-8 pr-7 font-mono text-[11px] text-slate-100 placeholder:text-slate-500 focus:border-white/30 focus:outline-none"
                      />
                      {auditSearch && (
                        <button
                          type="button"
                          onClick={() => setAuditSearch('')}
                          className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-500 hover:text-slate-200"
                          aria-label="Limpar busca"
                        >
                          <X className="h-3 w-3" />
                        </button>
                      )}
                    </div>
                    <span className="font-mono text-[11px] text-slate-400 tabular-nums">
                      {formatPtBrNumber(filteredAuditRecords.length)}{' '}
                      {filteredAuditRecords.length === 1 ? 'linha' : 'linhas'}
                    </span>
                  </div>

                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-white/10 text-slate-400">
                        <th className="py-2 pr-3 font-medium">Linha</th>
                        <th className="py-2 px-3 font-medium">Posição</th>
                        {isPickingUserRankingEnabled && (
                          <th className="py-2 px-3 font-medium">Usuário</th>
                        )}
                        {isPickingC1KardexEnabled ? (
                          <>
                            <th className="py-2 px-3 font-medium">ILPN</th>
                            <th className="py-2 px-3 font-medium">PLT</th>
                            <th className="py-2 px-3 font-medium">Origem C1-</th>
                            <th className="py-2 px-3 font-medium">RUA</th>
                            <th className="py-2 px-3 font-medium">Commodities</th>
                            <th className="py-2 px-3 font-medium">Departamento</th>
                          </>
                        ) : (
                          isPickingUserRankingEnabled && (
                            <th className="py-2 px-3 font-medium">ILPN</th>
                          )
                        )}
                        <th className="py-2 px-3 font-medium">Dia</th>
                        <th className="py-2 px-3 text-right font-medium">Qtd</th>
                        {!isPickingC1KardexEnabled &&
                          columns.slice(0, 3).map((col) => (
                            <th key={col.letter} className="py-2 pl-3 font-medium">
                              {col.header || col.letter}
                            </th>
                          ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/[0.06]">
                      {filteredAuditRecords.slice(0, 300).map((rec, idx) => {
                        const kardex = isPickingC1KardexEnabled
                          ? resolveAuditRecordKardex(rec)
                          : null;
                        const auditRua = kardex
                          ? resolvePickingRua(
                              kardex.origin?.position,
                              rec.rawPosition || rec.normalizedCode
                            )
                          : '—';
                        return (
                          <tr key={`${rec.rowNumber}-${idx}`} className="hover:bg-white/[0.04]">
                            <td className="py-2 pr-3 font-mono text-slate-500 tabular-nums">
                              #{rec.rowNumber}
                            </td>
                            <td className="py-2 px-3 font-mono font-medium text-white">
                              {rec.rawPosition}
                            </td>
                            {isPickingUserRankingEnabled && (
                              <td className="py-2 px-3 font-mono text-amber-200/95">
                                {rec.user || <span className="text-slate-600">—</span>}
                              </td>
                            )}
                            {isPickingC1KardexEnabled && kardex ? (
                              <>
                                <td className="py-2 px-3 font-mono text-sky-200">
                                  {kardex.ilpn || <span className="text-slate-500">—</span>}
                                </td>
                                <td className="py-2 px-3 font-mono text-cyan-200">
                                  {kardex.plt || <span className="text-slate-500">—</span>}
                                </td>
                                <td className="py-2 px-3 font-mono text-[11px]">
                                  {kardex.origin ? (
                                    <span className="inline-flex flex-wrap items-center gap-1.5">
                                      <span className="font-medium text-emerald-300">
                                        {kardex.origin.position}
                                      </span>
                                      {kardex.origin.reportDateLabel &&
                                        kardex.origin.reportDateLabel !== '—' && (
                                          <span className="rounded border border-emerald-500/25 bg-emerald-500/10 px-1.5 py-0.5 text-[10px] text-emerald-200/90 tabular-nums">
                                            {kardex.origin.reportDateLabel}
                                          </span>
                                        )}
                                    </span>
                                  ) : (
                                    <span className="text-slate-500 italic">
                                      {NO_C1_HISTORY_LABEL}
                                    </span>
                                  )}
                                </td>
                                <td className="py-2 px-3 font-mono text-[11px] whitespace-nowrap">
                                  {auditRua !== '—' ? (
                                    <span className="font-semibold text-emerald-200">
                                      {auditRua}
                                    </span>
                                  ) : (
                                    <span className="text-slate-500">—</span>
                                  )}
                                </td>
                                <td
                                  className="max-w-[160px] truncate py-2 px-3 font-mono text-[11px] text-amber-200/90"
                                  title={
                                    rec.commodity ||
                                    c1KardexData
                                      .lookupMetaByIlpnOrPlt(kardex.ilpn, kardex.plt)
                                      .commodities.join(' · ') ||
                                    ''
                                  }
                                >
                                  {rec.commodity ||
                                    c1KardexData
                                      .lookupMetaByIlpnOrPlt(kardex.ilpn, kardex.plt)
                                      .commodities.join(', ') || (
                                      <span className="text-slate-500">—</span>
                                    )}
                                </td>
                                <td
                                  className="max-w-[160px] truncate py-2 px-3 font-mono text-[11px] text-violet-200/90"
                                  title={
                                    rec.department ||
                                    c1KardexData
                                      .lookupMetaByIlpnOrPlt(kardex.ilpn, kardex.plt)
                                      .departments.join(' · ') ||
                                    ''
                                  }
                                >
                                  {rec.department ||
                                    c1KardexData
                                      .lookupMetaByIlpnOrPlt(kardex.ilpn, kardex.plt)
                                      .departments.join(', ') || (
                                      <span className="text-slate-500">—</span>
                                    )}
                                </td>
                              </>
                            ) : (
                              isPickingUserRankingEnabled && (
                                <td className="py-2 px-3 font-mono text-sky-200">
                                  {rec.ilpn || <span className="text-slate-500">—</span>}
                                </td>
                              )
                            )}
                            <td className="py-2 px-3 font-mono text-slate-300">{rec.dateLabel}</td>
                            <td className="py-2 px-3 text-right font-mono font-semibold text-white tabular-nums">
                              {formatPtBrNumber(rec.quantity)}
                            </td>
                            {!isPickingC1KardexEnabled &&
                              columns.slice(0, 3).map((col) => (
                                <td
                                  key={col.letter}
                                  className="max-w-[140px] truncate py-2 pl-3 text-slate-400"
                                  title={rec.rawRow[col.index]?.formatted || ''}
                                >
                                  {rec.rawRow[col.index]?.formatted || '—'}
                                </td>
                              ))}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                  {filteredAuditRecords.length > 300 && (
                    <p className="mt-4 text-center font-mono text-xs text-slate-500">
                      Exibindo as primeiras 300 linhas de {formatPtBrNumber(filteredAuditRecords.length)}. Filtre por usuário, data ou exporte para Excel.
                    </p>
                  )}
                </div>
              </div>
            </div>
          );
        })()}
      {/* Full-Screen Breakdown Modal when Clicking Any Alert Tier */}
      {modalTierKey &&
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
              ? deadlineTiers.decision48h
              : tierKey === 'critical_7d'
                ? deadlineTiers.critical7d
                : deadlineTiers.adjustableOver7d;
          const tierGroups = tierStats.groups;
          const tierRecords = tierStats.recordsList;
          const NO_C1_HISTORY_LABEL = 'Sem histórico C1-';

          const resolveCutoffIso = (dateKey?: string, isCalendarDate?: boolean): string => {
            if (isCalendarDate && dateKey) {
              const isoMatch = dateKey.trim().match(/^(\d{4}-\d{2}-\d{2})/);
              if (isoMatch) return isoMatch[1];
            }
            return c1KardexData.previousFileDateIso;
          };

          const findLatestOriginUpToCutoff = <T extends { reportDateIso: string }>(
            entries: T[] | undefined,
            cutoffIso: string
          ): T | undefined => {
            if (!entries || entries.length === 0) return undefined;
            if (!cutoffIso) return entries[0];
            return entries.find(
              (entry) => Boolean(entry.reportDateIso) && entry.reportDateIso <= cutoffIso
            );
          };

          const resolvePltOrigin = (
            pltCode: string,
            childIlpns?: Record<string, number>,
            cutoffIso?: string
          ): { position: string; reportDateLabel: string } | undefined => {
            if (!isPickingC1KardexEnabled) return undefined;
            const effectiveCutoff = cutoffIso ?? c1KardexData.previousFileDateIso;
            const cleanPlt = pltCode.trim().toUpperCase();
            const direct = cleanPlt
              ? findLatestOriginUpToCutoff(c1KardexData.byPlt.get(cleanPlt), effectiveCutoff)
              : undefined;
            if (direct) return direct;
            if (childIlpns) {
              let bestViaIlpn:
                | { position: string; reportDateIso: string; reportDateLabel: string }
                | undefined;
              for (const ilpnCode of Object.keys(childIlpns)) {
                const cleanIlpn = ilpnCode.trim().toUpperCase();
                if (!cleanIlpn) continue;
                const viaIlpn = findLatestOriginUpToCutoff(
                  c1KardexData.byIlpn.get(cleanIlpn),
                  effectiveCutoff
                );
                if (
                  viaIlpn &&
                  (!bestViaIlpn || viaIlpn.reportDateIso > bestViaIlpn.reportDateIso)
                ) {
                  bestViaIlpn = viaIlpn;
                }
              }
              if (bestViaIlpn) return bestViaIlpn;
            }
            return undefined;
          };

          const resolveIlpnKardex = (
            ilpnCode: string,
            knownPlt?: string,
            cutoffIso?: string
          ): {
            plt: string;
            origin?: { position: string; reportDateLabel: string };
          } => {
            if (!isPickingC1KardexEnabled) {
              return { plt: knownPlt || '' };
            }
            const effectiveCutoff = cutoffIso ?? c1KardexData.previousFileDateIso;
            const cleanIlpn = ilpnCode.trim().toUpperCase();
            const ilpnHist = cleanIlpn
              ? findLatestOriginUpToCutoff(c1KardexData.byIlpn.get(cleanIlpn), effectiveCutoff)
              : undefined;
            const resolvedPlt = (knownPlt ? knownPlt.trim().toUpperCase() : '') || ilpnHist?.plt || '';
            const origin =
              ilpnHist ||
              (resolvedPlt
                ? findLatestOriginUpToCutoff(
                    c1KardexData.byPlt.get(resolvedPlt.trim().toUpperCase()),
                    effectiveCutoff
                  )
                : undefined);
            return { plt: resolvedPlt, origin };
          };

          const formatC1OriginText = (
            origin: { position: string; reportDateLabel: string } | undefined
          ): string => {
            if (!origin) return NO_C1_HISTORY_LABEL;
            return origin.reportDateLabel && origin.reportDateLabel !== '—'
              ? `${origin.position} (${origin.reportDateLabel})`
              : origin.position;
          };

          const renderC1OriginCell = (
            origin: { position: string; reportDateLabel: string } | undefined
          ) => {
            if (!origin) {
              return <span className="text-slate-500 italic">{NO_C1_HISTORY_LABEL}</span>;
            }
            return (
              <span className="inline-flex flex-wrap items-center gap-1.5">
                <span className="font-mono font-medium text-emerald-300">{origin.position}</span>
                {origin.reportDateLabel && origin.reportDateLabel !== '—' && (
                  <span className="rounded border border-emerald-500/25 bg-emerald-500/10 px-1.5 py-0.5 font-mono text-[10px] text-emerald-200/90 tabular-nums">
                    {origin.reportDateLabel}
                  </span>
                )}
              </span>
            );
          };

          const hasAnyCommodityOrDept = tierRecords.some(
            (r) =>
              r.commodities.length > 0 ||
              r.departments.length > 0 ||
              Object.values(r.pltMeta || {}).some(
                (m) => m.commodities.length > 0 || m.departments.length > 0
              ) ||
              Object.values(r.ilpnMeta || {}).some(
                (m) => m.commodities.length > 0 || m.departments.length > 0
              )
          );

          const resolveUiRowMeta = (
            rec: (typeof tierRecords)[number],
            pltCode?: string,
            ilpnCode?: string
          ) => {
            const ilpnM = ilpnCode ? rec.ilpnMeta?.[ilpnCode] : undefined;
            const pltM = pltCode ? rec.pltMeta?.[pltCode] : undefined;
            const commodities =
              (ilpnM && ilpnM.commodities.length > 0 ? ilpnM.commodities : undefined) ||
              (pltM && pltM.commodities.length > 0 ? pltM.commodities : undefined) ||
              rec.commodities ||
              [];
            const departments =
              (ilpnM && ilpnM.departments.length > 0 ? ilpnM.departments : undefined) ||
              (pltM && pltM.departments.length > 0 ? pltM.departments : undefined) ||
              rec.departments ||
              [];
            return { commodities, departments };
          };

          const renderMetaListCell = (
            values: string[],
            tone: 'amber' | 'violet',
            compact = false
          ) => {
            if (!values || values.length === 0) {
              return <span className="text-slate-500">—</span>;
            }
            const fullText = values.join(' · ');
            const preview = values.slice(0, 2).join(', ');
            const extraCount = values.length - 2;
            const textClass =
              tone === 'amber'
                ? compact
                  ? 'text-amber-200/80'
                  : 'text-amber-200/95'
                : compact
                  ? 'text-violet-200/80'
                  : 'text-violet-200/95';
            const badgeClass =
              tone === 'amber'
                ? 'border-amber-500/30 bg-amber-500/10 text-amber-200'
                : 'border-violet-500/30 bg-violet-500/10 text-violet-200';
            return (
              <span
                className="inline-flex max-w-[200px] items-center gap-1.5"
                title={fullText}
              >
                <span className={`truncate ${textClass}`}>{preview}</span>
                {extraCount > 0 && (
                  <span
                    className={`shrink-0 rounded border px-1.5 py-0.5 font-mono text-[10px] tabular-nums ${badgeClass}`}
                  >
                    +{extraCount}
                  </span>
                )}
              </span>
            );
          };

          const renderRuaCell = (rua: string, compact = false) => {
            if (!rua || rua === '—') {
              return <span className="text-slate-500">—</span>;
            }
            return (
              <span
                className={
                  compact
                    ? 'font-mono font-medium text-emerald-200/80 whitespace-nowrap'
                    : 'font-mono font-semibold text-emerald-200 whitespace-nowrap'
                }
              >
                {rua}
              </span>
            );
          };

          const listMatchesQuery = (values: string[] | undefined, query: string) =>
            Boolean(values && values.some((v) => v.toLowerCase().includes(query)));

          const q = tierModalSearch.trim().toLowerCase();
          const recordMatchesQuery = (rec: (typeof tierRecords)[number]) => {
            if (!q) return true;
            const recRua =
              extractRuaFromPosition(rec.rawPosition) !== '—'
                ? extractRuaFromPosition(rec.rawPosition)
                : extractRuaFromPosition(rec.normalizedCode);
            if (
              rec.rawPosition.toLowerCase().includes(q) ||
              rec.normalizedCode.toLowerCase().includes(q) ||
              recRua.toLowerCase().includes(q) ||
              rec.dateLabel.toLowerCase().includes(q) ||
              listMatchesQuery(rec.commodities, q) ||
              listMatchesQuery(rec.departments, q)
            ) {
              return true;
            }
            const recCutoffIso = resolveCutoffIso(rec.dateKey, rec.isCalendarDate);
            if (
              Object.keys(rec.plts).some((pltCode) => {
                if (pltCode.toLowerCase().includes(q)) return true;
                const pltM = rec.pltMeta?.[pltCode];
                if (
                  listMatchesQuery(pltM?.commodities, q) ||
                  listMatchesQuery(pltM?.departments, q)
                ) {
                  return true;
                }
                const childIlpns = rec.pltIlpns[pltCode];
                if (isPickingC1KardexEnabled) {
                  const pltOrigin = resolvePltOrigin(pltCode, childIlpns, recCutoffIso);
                  if (formatC1OriginText(pltOrigin).toLowerCase().includes(q)) return true;
                  if (
                    resolvePickingRua(pltOrigin?.position, rec.normalizedCode)
                      .toLowerCase()
                      .includes(q)
                  ) {
                    return true;
                  }
                }
                if (childIlpns) {
                  return Object.keys(childIlpns).some((ilpnCode) => {
                    if (ilpnCode.toLowerCase().includes(q)) return true;
                    const ilpnM = rec.ilpnMeta?.[ilpnCode];
                    if (
                      listMatchesQuery(ilpnM?.commodities, q) ||
                      listMatchesQuery(ilpnM?.departments, q)
                    ) {
                      return true;
                    }
                    if (isPickingC1KardexEnabled) {
                      const ilpnRes = resolveIlpnKardex(ilpnCode, pltCode, recCutoffIso);
                      if (formatC1OriginText(ilpnRes.origin).toLowerCase().includes(q)) return true;
                      if (
                        resolvePickingRua(ilpnRes.origin?.position, rec.normalizedCode)
                          .toLowerCase()
                          .includes(q)
                      ) {
                        return true;
                      }
                    }
                    return false;
                  });
                }
                return false;
              })
            ) {
              return true;
            }
            return Object.entries(rec.ilpns).some(([ilpnCode, info]) => {
              if (ilpnCode.toLowerCase().includes(q)) return true;
              const ilpnM = rec.ilpnMeta?.[ilpnCode];
              if (
                listMatchesQuery(ilpnM?.commodities, q) ||
                listMatchesQuery(ilpnM?.departments, q)
              ) {
                return true;
              }
              const resolved = resolveIlpnKardex(ilpnCode, info.plt, recCutoffIso);
              if (resolved.plt && resolved.plt.toLowerCase().includes(q)) return true;
              if (isPickingC1KardexEnabled) {
                if (formatC1OriginText(resolved.origin).toLowerCase().includes(q)) {
                  return true;
                }
                if (
                  resolvePickingRua(resolved.origin?.position, rec.normalizedCode)
                    .toLowerCase()
                    .includes(q)
                ) {
                  return true;
                }
              }
              return false;
            });
          };

          const isTierFilteredOnDashboard = selectedTier === tierKey;

          return createPortal(
            <div
              role="dialog"
              aria-modal="true"
              aria-label={`Linhas em ${meta.title} — ${meta.tag}`}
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
                    <h2 className="text-base font-bold tracking-tight text-white sm:text-lg">
                      {meta.title} · {meta.tag}
                    </h2>
                    <p className="text-xs text-slate-400 tabular-nums">
                      {tierGroups.length}{' '}
                      {tierGroups.length === 1 ? 'local' : 'locais'} ·{' '}
                      {tierRecords.length}{' '}
                      {tierRecords.length === 1 ? 'data' : 'datas'} ·{' '}
                      {formatPtBrNumber(tierStats.totalPltsCount)}{' '}
                      {tierStats.totalPltsCount === 1 ? 'PLT' : 'PLTs'}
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
                      placeholder={
                        isPickingC1KardexEnabled
                          ? 'Buscar posição, RUA, ILPN, PLT, Commodities, Depto, C1- ou data...'
                          : 'Buscar posição, RUA, PLT, Commodities, Depto ou data...'
                      }
                      className="h-9 w-64 rounded-lg border border-white/[0.1] bg-white/[0.04] pl-8 pr-8 text-xs text-white placeholder:text-slate-500 focus:border-white/25 focus:outline-none sm:w-80"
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
                    disabled={isExportingTierExcel}
                    onClick={async () => {
                      if (isExportingTierExcel) return;
                      setIsExportingTierExcel(true);
                      try {
                        const activeGroups = tierGroups.filter(
                          (grp) => tierModalLocFilter === 'ALL' || tierModalLocFilter === grp.code
                        );
                        const activeTotalQty = activeGroups.reduce(
                          (sum, g) => sum + Math.max(0, g.qty),
                          0
                        );

                        const detailRows: PickingAlertExportDetailRow[] = [];
                        const localSummary: PickingAlertExportLocalSummary[] = [];
                        const dateSummary: PickingAlertExportDateSummary[] = [];
                        const allPltSet = new Set<string>();
                        const allIlpnSet = new Set<string>();

                        const extractOriginParts = (
                          origin: { position: string; reportDateLabel: string } | undefined
                        ): { origemC1: string; dataC1: string } => {
                          if (!origin) {
                            return { origemC1: NO_C1_HISTORY_LABEL, dataC1: '—' };
                          }
                          return {
                            origemC1: origin.position,
                            dataC1:
                              origin.reportDateLabel && origin.reportDateLabel !== '—'
                                ? origin.reportDateLabel
                                : '—',
                          };
                        };

                        activeGroups.forEach((grp) => {
                          const grpRecords = tierRecords.filter(
                            (r) => r.normalizedCode === grp.code
                          );
                          const grpPltSet = new Set<string>();
                          const grpIlpnSet = new Set<string>();

                          grpRecords.forEach((rec) => {
                            const recCutoffIso = resolveCutoffIso(
                              rec.dateKey,
                              rec.isCalendarDate
                            );
                            const pltEntries = Object.entries(rec.plts);
                            const ilpnEntries = Object.entries(rec.ilpns);
                            const isDirectIlpnMode =
                              isPickingC1KardexEnabled &&
                              ilpnEntries.length > 0 &&
                              (rec.family === 'PICSHORT' || pltEntries.length === 0);

                            const recPltSet = new Set<string>();
                            const recIlpnSet = new Set<string>();
                            let emittedQtyForRec = 0;

                            const resolveRowMeta = (pltCode?: string, ilpnCode?: string) => {
                              const ilpnM = ilpnCode ? rec.ilpnMeta?.[ilpnCode] : undefined;
                              const pltM = pltCode ? rec.pltMeta?.[pltCode] : undefined;
                              const commList =
                                (ilpnM && ilpnM.commodities.length > 0 ? ilpnM.commodities : undefined) ||
                                (pltM && pltM.commodities.length > 0 ? pltM.commodities : undefined) ||
                                rec.commodities ||
                                [];
                              const deptList =
                                (ilpnM && ilpnM.departments.length > 0 ? ilpnM.departments : undefined) ||
                                (pltM && pltM.departments.length > 0 ? pltM.departments : undefined) ||
                                rec.departments ||
                                [];
                              return {
                                commodities: commList.length > 0 ? commList.join('\n') : '—',
                                departamento: deptList.length > 0 ? deptList.join('\n') : '—',
                              };
                            };

                            if (isDirectIlpnMode) {
                              ilpnEntries.forEach(([ilpnCode, info]) => {
                                const resolved = resolveIlpnKardex(
                                  ilpnCode,
                                  info.plt,
                                  recCutoffIso
                                );
                                recIlpnSet.add(ilpnCode);
                                grpIlpnSet.add(ilpnCode);
                                allIlpnSet.add(ilpnCode);
                                if (resolved.plt) {
                                  recPltSet.add(resolved.plt);
                                  grpPltSet.add(resolved.plt);
                                  allPltSet.add(resolved.plt);
                                }
                                const originParts = extractOriginParts(resolved.origin);
                                const rowMeta = resolveRowMeta(resolved.plt, ilpnCode);
                                detailRows.push({
                                  prazo: meta.title,
                                  local: rec.normalizedCode,
                                  data: rec.dateLabel,
                                  plt: resolved.plt || '—',
                                  ilpn: ilpnCode,
                                  commodities: rowMeta.commodities,
                                  departamento: rowMeta.departamento,
                                  origemC1: originParts.origemC1,
                                  dataC1: originParts.dataC1,
                                  quantidade: info.qty,
                                });
                                emittedQtyForRec += info.qty;
                              });

                              const remainder = rec.quantity - emittedQtyForRec;
                              if (remainder > 0.001) {
                                const rowMeta = resolveRowMeta();
                                detailRows.push({
                                  prazo: meta.title,
                                  local: rec.normalizedCode,
                                  data: rec.dateLabel,
                                  plt: '—',
                                  ilpn: 'Sem ILPN',
                                  commodities: rowMeta.commodities,
                                  departamento: rowMeta.departamento,
                                  origemC1: NO_C1_HISTORY_LABEL,
                                  dataC1: '—',
                                  quantidade: Number(remainder.toFixed(4)),
                                });
                              }
                            } else {
                              pltEntries.forEach(([pltCode, pltQty]) => {
                                recPltSet.add(pltCode);
                                grpPltSet.add(pltCode);
                                allPltSet.add(pltCode);

                                const childIlpnMap = rec.pltIlpns[pltCode] || {};
                                const childIlpnEntries = Object.entries(childIlpnMap);
                                const pltOrigin = resolvePltOrigin(
                                  pltCode,
                                  childIlpnMap,
                                  recCutoffIso
                                );

                                if (isPickingC1KardexEnabled && childIlpnEntries.length > 0) {
                                  const sumChildQty = childIlpnEntries.reduce(
                                    (s, [, q]) => s + q,
                                    0
                                  );

                                  if (sumChildQty <= pltQty + 0.001) {
                                    childIlpnEntries.forEach(([ilpnCode, ilpnQty]) => {
                                      recIlpnSet.add(ilpnCode);
                                      grpIlpnSet.add(ilpnCode);
                                      allIlpnSet.add(ilpnCode);
                                      const ilpnResolved = resolveIlpnKardex(
                                        ilpnCode,
                                        pltCode,
                                        recCutoffIso
                                      );
                                      const originParts = extractOriginParts(
                                        ilpnResolved.origin || pltOrigin
                                      );
                                      const rowMeta = resolveRowMeta(pltCode, ilpnCode);
                                      detailRows.push({
                                        prazo: meta.title,
                                        local: rec.normalizedCode,
                                        data: rec.dateLabel,
                                        plt: pltCode,
                                        ilpn: ilpnCode,
                                        commodities: rowMeta.commodities,
                                        departamento: rowMeta.departamento,
                                        origemC1: originParts.origemC1,
                                        dataC1: originParts.dataC1,
                                        quantidade: ilpnQty,
                                      });
                                      emittedQtyForRec += ilpnQty;
                                    });

                                    const pltRemainder = pltQty - sumChildQty;
                                    if (pltRemainder > 0.001) {
                                      const originParts = extractOriginParts(pltOrigin);
                                      const rowMeta = resolveRowMeta(pltCode);
                                      detailRows.push({
                                        prazo: meta.title,
                                        local: rec.normalizedCode,
                                        data: rec.dateLabel,
                                        plt: pltCode,
                                        ilpn: 'Sem ILPN',
                                        commodities: rowMeta.commodities,
                                        departamento: rowMeta.departamento,
                                        origemC1: originParts.origemC1,
                                        dataC1: originParts.dataC1,
                                        quantidade: Number(pltRemainder.toFixed(4)),
                                      });
                                      emittedQtyForRec += pltRemainder;
                                    }
                                  } else {
                                    childIlpnEntries.forEach(([ilpnCode]) => {
                                      recIlpnSet.add(ilpnCode);
                                      grpIlpnSet.add(ilpnCode);
                                      allIlpnSet.add(ilpnCode);
                                    });
                                    const originParts = extractOriginParts(pltOrigin);
                                    const rowMeta = resolveRowMeta(pltCode);
                                    detailRows.push({
                                      prazo: meta.title,
                                      local: rec.normalizedCode,
                                      data: rec.dateLabel,
                                      plt: pltCode,
                                      ilpn:
                                        childIlpnEntries.length === 1
                                          ? childIlpnEntries[0][0]
                                          : `${childIlpnEntries.length} ILPNs`,
                                      commodities: rowMeta.commodities,
                                      departamento: rowMeta.departamento,
                                      origemC1: originParts.origemC1,
                                      dataC1: originParts.dataC1,
                                      quantidade: pltQty,
                                    });
                                    emittedQtyForRec += pltQty;
                                  }
                                } else {
                                  const originParts = extractOriginParts(pltOrigin);
                                  const rowMeta = resolveRowMeta(pltCode);
                                  detailRows.push({
                                    prazo: meta.title,
                                    local: rec.normalizedCode,
                                    data: rec.dateLabel,
                                    plt: pltCode,
                                    ilpn: '—',
                                    commodities: rowMeta.commodities,
                                    departamento: rowMeta.departamento,
                                    origemC1: originParts.origemC1,
                                    dataC1: originParts.dataC1,
                                    quantidade: pltQty,
                                  });
                                  emittedQtyForRec += pltQty;
                                }
                              });

                              if (isPickingC1KardexEnabled) {
                                const orphanIlpnEntries = ilpnEntries.filter(
                                  ([, info]) => !info.plt
                                );
                                orphanIlpnEntries.forEach(([ilpnCode, info]) => {
                                  const resolved = resolveIlpnKardex(
                                    ilpnCode,
                                    info.plt,
                                    recCutoffIso
                                  );
                                  recIlpnSet.add(ilpnCode);
                                  grpIlpnSet.add(ilpnCode);
                                  allIlpnSet.add(ilpnCode);
                                  if (resolved.plt) {
                                    recPltSet.add(resolved.plt);
                                    grpPltSet.add(resolved.plt);
                                    allPltSet.add(resolved.plt);
                                  }
                                  const originParts = extractOriginParts(resolved.origin);
                                  const rowMeta = resolveRowMeta(resolved.plt, ilpnCode);
                                  detailRows.push({
                                    prazo: meta.title,
                                    local: rec.normalizedCode,
                                    data: rec.dateLabel,
                                    plt: resolved.plt || '—',
                                    ilpn: ilpnCode,
                                    commodities: rowMeta.commodities,
                                    departamento: rowMeta.departamento,
                                    origemC1: originParts.origemC1,
                                    dataC1: originParts.dataC1,
                                    quantidade: info.qty,
                                  });
                                  emittedQtyForRec += info.qty;
                                });
                              }

                              const recRemainder = rec.quantity - emittedQtyForRec;
                              if (recRemainder > 0.001) {
                                const rowMeta = resolveRowMeta();
                                detailRows.push({
                                  prazo: meta.title,
                                  local: rec.normalizedCode,
                                  data: rec.dateLabel,
                                  plt: '—',
                                  ilpn: 'Sem identificação',
                                  commodities: rowMeta.commodities,
                                  departamento: rowMeta.departamento,
                                  origemC1: NO_C1_HISTORY_LABEL,
                                  dataC1: '—',
                                  quantidade: Number(recRemainder.toFixed(4)),
                                });
                              }
                            }

                            dateSummary.push({
                              local: rec.normalizedCode,
                              data: rec.dateLabel,
                              pltsCount: recPltSet.size,
                              ilpnsCount: recIlpnSet.size,
                              quantidade: rec.quantity,
                              sharePct:
                                activeTotalQty > 0 ? (rec.quantity / activeTotalQty) * 100 : 0,
                            });
                          });

                          localSummary.push({
                            local: grp.code,
                            datasCount: grpRecords.length,
                            pltsCount: grpPltSet.size,
                            ilpnsCount: grpIlpnSet.size,
                            quantidade: grp.qty,
                            sharePct: activeTotalQty > 0 ? (grp.qty / activeTotalQty) * 100 : 0,
                          });
                        });

                        await exportPickingAlertToExcel({
                          tierKey,
                          tierTitle: meta.title,
                          tierTag: meta.tag,
                          locFilterLabel:
                            tierModalLocFilter === 'ALL' ? 'Todos os locais' : tierModalLocFilter,
                          totalPanelSharePct: tierStats.sharePct,
                          includeC1Kardex: isPickingC1KardexEnabled,
                          detailRows,
                          localSummary,
                          dateSummary,
                          uniquePltsCount: allPltSet.size,
                          uniqueIlpnsCount: allIlpnSet.size,
                        });
                      } catch (err) {
                        console.error('Erro ao exportar Excel formatado:', err);
                      } finally {
                        setIsExportingTierExcel(false);
                      }
                    }}
                    className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-white/15 bg-white/[0.05] px-3.5 text-xs font-medium text-slate-200 transition-colors hover:bg-white/[0.12] hover:text-white disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>{isExportingTierExcel ? 'Gerando Excel...' : 'Exportar Excel'}</span>
                  </button>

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
                    {isTierFilteredOnDashboard
                      ? 'Filtro ativo no painel (Limpar)'
                      : 'Filtrar painel por este prazo'}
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

              {/* Summary KPIs + Location Groups Strip */}
              <div className="border-b border-white/[0.07] bg-white/[0.015] px-6 py-4 space-y-4 shrink-0">
                <div className="grid grid-cols-2 gap-4 sm:grid-cols-4">
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      Quantidade pendente
                    </div>
                    <div className="mt-0.5 font-mono text-xl font-bold text-white tabular-nums sm:text-2xl">
                      {formatPtBrNumber(tierStats.qty)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      Locais ativos
                    </div>
                    <div className="mt-0.5 font-mono text-xl font-bold text-slate-200 tabular-nums sm:text-2xl">
                      {formatPtBrNumber(tierStats.locationsCount)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      PLTs únicos
                    </div>
                    <div className="mt-0.5 font-mono text-xl font-bold text-slate-200 tabular-nums sm:text-2xl">
                      {formatPtBrNumber(tierStats.totalPltsCount)}
                    </div>
                  </div>
                  <div>
                    <div className="text-[11px] font-medium text-slate-400">
                      Participação no total
                    </div>
                    <div className={`mt-0.5 font-mono text-xl font-bold tabular-nums sm:text-2xl ${meta.textClass}`}>
                      {tierStats.sharePct.toLocaleString('pt-BR', {
                        minimumFractionDigits: 1,
                        maximumFractionDigits: 1,
                      })}
                      %
                    </div>
                  </div>
                </div>

                {tierGroups.length > 0 && (
                  <div className="space-y-2">
                    <div className="flex items-center justify-between text-[11px] font-medium text-slate-400">
                      <span>Locais neste prazo (Clique para ver ILPNs e PLTs)</span>
                      {tierModalLocFilter !== 'ALL' && (
                        <button
                          type="button"
                          onClick={() => setTierModalLocFilter('ALL')}
                          className="text-xs text-slate-300 hover:text-white underline underline-offset-2"
                        >
                          Mostrar todos os locais
                        </button>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {tierGroups.map((grp) => {
                        const activeLoc = tierModalLocFilter === grp.code;
                        return (
                          <button
                            key={grp.code}
                            type="button"
                            onClick={() =>
                              setTierModalLocFilter((prev) =>
                                prev === grp.code ? 'ALL' : grp.code
                              )
                            }
                            className={`flex items-center gap-2.5 rounded-lg border px-3 py-1.5 text-left transition-colors cursor-pointer ${
                              activeLoc
                                ? 'border-white/35 bg-white/[0.12] text-white'
                                : 'border-white/[0.08] bg-white/[0.03] text-slate-300 hover:bg-white/[0.07] hover:text-white'
                            }`}
                          >
                            <span
                              className="h-2.5 w-2.5 rounded-sm shrink-0"
                              style={{ backgroundColor: grp.color }}
                            />
                            <span className="font-mono text-xs font-medium">{grp.code}</span>
                            <span className="font-mono text-xs font-semibold text-white tabular-nums">
                              {formatPtBrNumber(grp.qty)}
                            </span>
                            <span className="font-mono text-[10.5px] text-slate-400 tabular-nums">
                              {grp.sharePct.toLocaleString('pt-BR', {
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

              {tierRecords.length > 0 && !hasAnyCommodityOrDept && (
                <div className="border-b border-amber-500/20 bg-amber-500/[0.07] px-6 py-2.5 text-xs text-amber-200/90 shrink-0">
                  Os arquivos atuais de Picking e Estoque Geral foram importados antes da captura das
                  colunas <strong className="text-amber-100">G (Commodities)</strong> e{' '}
                  <strong className="text-amber-100">K (Departamento)</strong>. Reanexe o relatório
                  do Picking ou do Estoque Geral para cruzar automaticamente pela{' '}
                  <strong className="text-amber-100">ILPN (Coluna E)</strong>.
                </div>
              )}

              {tierModalLocFilter !== 'ALL' && (
                <div className="border-b border-white/[0.06] bg-white/[0.02] px-6 py-2.5 flex items-center justify-between text-xs shrink-0">
                  <span className="font-mono text-slate-300">
                    Exibindo linhas detalhadas para a posição: <strong className="text-white">{tierModalLocFilter}</strong>
                  </span>
                  <button
                    type="button"
                    onClick={() => setTierModalLocFilter('ALL')}
                    className="font-mono text-blue-400 hover:text-blue-300 underline"
                  >
                    ← Voltar para resumo de posições ({tierGroups.length})
                  </button>
                </div>
              )}

              {/* Full-Screen Positions Table */}
              <div className="flex-1 min-h-0 overflow-y-auto px-6 py-4">
                {tierGroups.filter((grp) => tierModalLocFilter === 'ALL' || tierModalLocFilter === grp.code).length === 0 ? (
                  <div className="flex h-full min-h-[200px] items-center justify-center text-sm text-slate-500">
                    Nenhum local encontrado.
                  </div>
                ) : (
                  <table className="w-full border-collapse text-left text-xs sm:text-[13px]">
                    <thead className="sticky top-0 z-10 bg-[#070A11] border-b border-white/10 text-slate-400">
                      <tr>
                        <th className="py-3 px-4 font-medium">Posição / Local</th>
                        <th className="py-3 px-4 font-medium">ILPN</th>
                        <th className="py-3 px-4 font-medium">PLT</th>
                        {isPickingC1KardexEnabled && (
                          <th className="py-3 px-4 font-medium">Origem C1-</th>
                        )}
                        <th className="py-3 px-4 font-medium">RUA</th>
                        <th className="py-3 px-4 font-medium">Commodities</th>
                        <th className="py-3 px-4 font-medium">Departamento</th>
                        <th className="py-3 px-4 font-medium">Local</th>
                        <th className="py-3 px-4 font-medium">Data</th>
                        <th className="py-3 px-4 text-right font-medium">Quantidade</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/[0.06]">
                      {tierGroups
                        .filter((grp) => tierModalLocFilter === 'ALL' || tierModalLocFilter === grp.code)
                        .filter(
                          (grp) =>
                            !q ||
                            grp.code.toLowerCase().includes(q) ||
                            tierRecords.some((r) => r.normalizedCode === grp.code && recordMatchesQuery(r))
                        )
                        .map((grp) => {
                          const locRecords = tierRecords.filter((r) => r.normalizedCode === grp.code);
                          const childRecords = locRecords.filter((r) => recordMatchesQuery(r));
                          const groupPltCount = locRecords.reduce((acc, r) => acc + r.pltCount, 0);
                          const groupIlpnCount = locRecords.reduce((acc, r) => acc + r.ilpnCount, 0);
                          const groupCommodities = Array.from(
                            new Set(locRecords.flatMap((r) => r.commodities || []))
                          ).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }));
                          const groupDepartments = Array.from(
                            new Set(locRecords.flatMap((r) => r.departments || []))
                          ).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }));

                          return (
                            <React.Fragment key={grp.code}>
                              <tr className="bg-white/[0.08] font-mono font-semibold text-white">
                                <td className="py-3 px-4">
                                  <span className="inline-flex items-center gap-2.5">
                                    <span
                                      className="h-3 w-3 rounded-sm shrink-0"
                                      style={{ backgroundColor: grp.color }}
                                    />
                                    <span>{grp.code}</span>
                                      <span className="text-xs text-slate-400 font-normal">
                                      ({locRecords.length} {locRecords.length === 1 ? 'data' : 'datas'}
                                      {groupPltCount > 0
                                        ? ` · ${groupPltCount} ${groupPltCount === 1 ? 'PLT' : 'PLTs'}`
                                        : isPickingC1KardexEnabled && groupIlpnCount > 0
                                          ? ` · ${groupIlpnCount} ${groupIlpnCount === 1 ? 'ILPN' : 'ILPNs'}`
                                          : ''})
                                    </span>
                                  </span>
                                </td>
                                <td className="py-3 px-4 text-slate-400">
                                  {isPickingC1KardexEnabled &&
                                  groupIlpnCount > 0 &&
                                  (grp.family === 'PICSHORT' || groupPltCount === 0) ? (
                                    <span className="inline-flex items-center rounded border border-cyan-500/25 bg-cyan-500/10 px-2 py-0.5 font-mono text-[11px] font-semibold text-cyan-200 tabular-nums">
                                      {groupIlpnCount} {groupIlpnCount === 1 ? 'ILPN' : 'ILPNs'}
                                    </span>
                                  ) : (
                                    '—'
                                  )}
                                </td>
                                <td className="py-3 px-4 text-slate-400">
                                  {groupPltCount > 0 ? (
                                    <span className="inline-flex items-center rounded border border-white/15 bg-white/[0.06] px-2 py-0.5 font-mono text-[11px] font-semibold text-slate-200 tabular-nums">
                                      {groupPltCount} {groupPltCount === 1 ? 'PLT' : 'PLTs'}
                                    </span>
                                  ) : (
                                    '—'
                                  )}
                                </td>
                                {isPickingC1KardexEnabled && (
                                  <td className="py-3 px-4 text-slate-400">—</td>
                                )}
                                <td className="py-3 px-4 font-mono text-xs font-normal">
                                  {renderRuaCell(extractRuaFromPosition(grp.code))}
                                </td>
                                <td className="py-3 px-4 font-mono text-xs font-normal">
                                  {renderMetaListCell(groupCommodities, 'amber')}
                                </td>
                                <td className="py-3 px-4 font-mono text-xs font-normal">
                                  {renderMetaListCell(groupDepartments, 'violet')}
                                </td>
                                <td className="py-3 px-4 text-slate-300">{grp.code}</td>
                                <td className="py-3 px-4 text-slate-400">—</td>
                                <td className="py-3 px-4 text-right tabular-nums text-white">
                                  {formatPtBrNumber(grp.qty)}{' '}
                                  <span className="text-xs text-slate-400 font-normal">
                                    ({grp.sharePct.toFixed(1)}%)
                                  </span>
                                </td>
                              </tr>
                              {childRecords.map((rec, rIdx) => {
                                const recCutoffIso = resolveCutoffIso(
                                  rec.dateKey,
                                  rec.isCalendarDate
                                );
                                const allPltEntries = Object.entries(rec.plts);
                                const allIlpnEntries = Object.entries(rec.ilpns);
                                const isDirectIlpnMode =
                                  isPickingC1KardexEnabled &&
                                  allIlpnEntries.length > 0 &&
                                  (rec.family === 'PICSHORT' || allPltEntries.length === 0);
                                const recBaseRua =
                                  extractRuaFromPosition(rec.rawPosition) !== '—'
                                    ? extractRuaFromPosition(rec.rawPosition)
                                    : extractRuaFromPosition(rec.normalizedCode);
                                const dateRowMatchesDirectly =
                                  !q ||
                                  rec.rawPosition.toLowerCase().includes(q) ||
                                  rec.normalizedCode.toLowerCase().includes(q) ||
                                  recBaseRua.toLowerCase().includes(q) ||
                                  rec.dateLabel.toLowerCase().includes(q);

                                const visibleIlpnEntries = isDirectIlpnMode
                                  ? dateRowMatchesDirectly
                                    ? allIlpnEntries
                                    : allIlpnEntries.filter(([ilpnCode, info]) => {
                                        if (ilpnCode.toLowerCase().includes(q)) return true;
                                        const res = resolveIlpnKardex(
                                          ilpnCode,
                                          info.plt,
                                          recCutoffIso
                                        );
                                        const rowMeta = resolveUiRowMeta(rec, res.plt, ilpnCode);
                                        if (
                                          listMatchesQuery(rowMeta.commodities, q) ||
                                          listMatchesQuery(rowMeta.departments, q)
                                        ) {
                                          return true;
                                        }
                                        if (res.plt && res.plt.toLowerCase().includes(q)) return true;
                                        if (
                                          resolvePickingRua(res.origin?.position, rec.normalizedCode)
                                            .toLowerCase()
                                            .includes(q)
                                        ) {
                                          return true;
                                        }
                                        return formatC1OriginText(res.origin)
                                          .toLowerCase()
                                          .includes(q);
                                      })
                                  : [];

                                const visiblePltEntries = !isDirectIlpnMode
                                  ? dateRowMatchesDirectly
                                    ? allPltEntries
                                    : allPltEntries.filter(([pltCode]) => {
                                        if (pltCode.toLowerCase().includes(q)) return true;
                                        const pltRowMeta = resolveUiRowMeta(rec, pltCode);
                                        if (
                                          listMatchesQuery(pltRowMeta.commodities, q) ||
                                          listMatchesQuery(pltRowMeta.departments, q)
                                        ) {
                                          return true;
                                        }
                                        const childIlpns = rec.pltIlpns[pltCode];
                                        if (isPickingC1KardexEnabled) {
                                          const pltOrigin = resolvePltOrigin(
                                            pltCode,
                                            childIlpns,
                                            recCutoffIso
                                          );
                                          if (formatC1OriginText(pltOrigin).toLowerCase().includes(q)) {
                                            return true;
                                          }
                                          if (
                                            resolvePickingRua(
                                              pltOrigin?.position,
                                              rec.normalizedCode
                                            )
                                              .toLowerCase()
                                              .includes(q)
                                          ) {
                                            return true;
                                          }
                                        }
                                        if (childIlpns) {
                                          return Object.keys(childIlpns).some((ilpnCode) => {
                                            if (ilpnCode.toLowerCase().includes(q)) return true;
                                            const ilpnRowMeta = resolveUiRowMeta(rec, pltCode, ilpnCode);
                                            if (
                                              listMatchesQuery(ilpnRowMeta.commodities, q) ||
                                              listMatchesQuery(ilpnRowMeta.departments, q)
                                            ) {
                                              return true;
                                            }
                                            if (isPickingC1KardexEnabled) {
                                              const ilpnRes = resolveIlpnKardex(
                                                ilpnCode,
                                                pltCode,
                                                recCutoffIso
                                              );
                                              if (
                                                formatC1OriginText(ilpnRes.origin)
                                                  .toLowerCase()
                                                  .includes(q) ||
                                                resolvePickingRua(
                                                  ilpnRes.origin?.position,
                                                  rec.normalizedCode
                                                )
                                                  .toLowerCase()
                                                  .includes(q)
                                              ) {
                                                return true;
                                              }
                                            }
                                            return false;
                                          });
                                        }
                                        return false;
                                      })
                                  : [];

                                const visibleOrphanIlpnEntries =
                                  !isDirectIlpnMode && isPickingC1KardexEnabled
                                    ? allIlpnEntries
                                        .filter(([, info]) => !info.plt)
                                        .filter(([ilpnCode, info]) => {
                                          if (dateRowMatchesDirectly) return true;
                                          if (ilpnCode.toLowerCase().includes(q)) return true;
                                          const res = resolveIlpnKardex(
                                            ilpnCode,
                                            info.plt,
                                            recCutoffIso
                                          );
                                          const rowMeta = resolveUiRowMeta(rec, res.plt, ilpnCode);
                                          if (
                                            listMatchesQuery(rowMeta.commodities, q) ||
                                            listMatchesQuery(rowMeta.departments, q)
                                          ) {
                                            return true;
                                          }
                                          if (res.plt && res.plt.toLowerCase().includes(q)) {
                                            return true;
                                          }
                                          if (
                                            resolvePickingRua(
                                              res.origin?.position,
                                              rec.normalizedCode
                                            )
                                              .toLowerCase()
                                              .includes(q)
                                          ) {
                                            return true;
                                          }
                                          return formatC1OriginText(res.origin)
                                            .toLowerCase()
                                            .includes(q);
                                        })
                                    : [];

                                const totalPltsForDate = allPltEntries.length;
                                const totalIlpnsForDate = allIlpnEntries.length;

                                return (
                                  <React.Fragment key={`${rec.rowNumber}-${rec.normalizedCode}-${rec.dateKey}-${rIdx}`}>
                                    <tr className="bg-white/[0.03] hover:bg-white/[0.05] transition-colors">
                                      <td className="py-2.5 px-4 pl-8 font-mono text-slate-200 font-medium">
                                        <span className="text-slate-500 mr-2">#{rec.rowNumber}</span>
                                        <span>{rec.rawPosition}</span>
                                        {totalPltsForDate > 0 && (
                                          <span className="ml-2.5 inline-flex items-center rounded border border-cyan-500/30 bg-cyan-500/10 px-2 py-0.5 font-mono text-[10.5px] font-semibold text-cyan-300 tabular-nums">
                                            {totalPltsForDate} {totalPltsForDate === 1 ? 'PLT' : 'PLTs'}
                                          </span>
                                        )}
                                        {isDirectIlpnMode && (
                                          <span className="ml-2 inline-flex items-center rounded border border-sky-500/30 bg-sky-500/10 px-2 py-0.5 font-mono text-[10.5px] font-semibold text-sky-300 tabular-nums">
                                            {totalIlpnsForDate} {totalIlpnsForDate === 1 ? 'ILPN' : 'ILPNs'}
                                          </span>
                                        )}
                                      </td>
                                      <td className="py-2.5 px-4 font-mono">
                                        {isDirectIlpnMode ? (
                                          <span className="inline-flex items-center rounded border border-sky-500/30 bg-sky-500/10 px-2 py-0.5 font-mono text-[11px] font-semibold text-sky-300 tabular-nums">
                                            {totalIlpnsForDate} {totalIlpnsForDate === 1 ? 'ILPN' : 'ILPNs'}
                                          </span>
                                        ) : (
                                          <span className="text-slate-500">—</span>
                                        )}
                                      </td>
                                      <td className="py-2.5 px-4 font-mono">
                                        {totalPltsForDate > 0 ? (
                                          <span className="inline-flex items-center rounded border border-cyan-500/30 bg-cyan-500/10 px-2 py-0.5 font-mono text-[11px] font-semibold text-cyan-300 tabular-nums">
                                            {totalPltsForDate} {totalPltsForDate === 1 ? 'PLT' : 'PLTs'}
                                          </span>
                                        ) : (
                                          <span className="text-slate-500">—</span>
                                        )}
                                      </td>
                                      {isPickingC1KardexEnabled && (
                                        <td className="py-2.5 px-4 font-mono text-slate-500">—</td>
                                      )}
                                      <td className="py-2.5 px-4 font-mono text-xs">
                                        {renderRuaCell(recBaseRua)}
                                      </td>
                                      <td className="py-2.5 px-4 font-mono text-xs">
                                        {renderMetaListCell(rec.commodities, 'amber')}
                                      </td>
                                      <td className="py-2.5 px-4 font-mono text-xs">
                                        {renderMetaListCell(rec.departments, 'violet')}
                                      </td>
                                      <td className="py-2.5 px-4 font-mono text-slate-300">
                                        {rec.normalizedCode}
                                      </td>
                                      <td className="py-2.5 px-4 font-mono text-slate-200 font-medium">
                                        {rec.dateLabel}
                                      </td>
                                      <td className="py-2.5 px-4 text-right font-mono font-semibold text-white tabular-nums">
                                        {formatPtBrNumber(rec.quantity)}
                                      </td>
                                    </tr>

                                    {/* PICSHORT e posições transitórias sem PLT: lista ILPNs abaixo da data com PLT e Origem C1- (corte pela Coluna S) */}
                                    {isDirectIlpnMode &&
                                      visibleIlpnEntries.map(([ilpnCode, info], iIdx) => {
                                        const resolved = resolveIlpnKardex(
                                          ilpnCode,
                                          info.plt,
                                          recCutoffIso
                                        );
                                        const ilpnRowMeta = resolveUiRowMeta(rec, resolved.plt, ilpnCode);
                                        const ilpnRua = resolvePickingRua(
                                          resolved.origin?.position,
                                          rec.normalizedCode
                                        );
                                        return (
                                          <tr
                                            key={`${rec.rowNumber}-${rec.normalizedCode}-${rec.dateKey}-ilpn-${ilpnCode}-${iIdx}`}
                                            className="hover:bg-white/[0.04] transition-colors bg-white/[0.01]"
                                          >
                                            <td className="py-2 px-4 pl-12 font-mono text-slate-400">
                                              <span className="text-slate-600 mr-1.5">↳</span> {ilpnCode}
                                            </td>
                                            <td className="py-2 px-4 font-mono font-medium text-sky-200">
                                              {ilpnCode}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-slate-200">
                                              {resolved.plt ? (
                                                <span className="font-medium text-cyan-200">
                                                  {resolved.plt}
                                                </span>
                                              ) : (
                                                <span className="text-slate-500">—</span>
                                              )}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderC1OriginCell(resolved.origin)}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderRuaCell(ilpnRua)}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderMetaListCell(ilpnRowMeta.commodities, 'amber')}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderMetaListCell(ilpnRowMeta.departments, 'violet')}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-slate-400">
                                              {rec.normalizedCode}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-slate-400">
                                              {rec.dateLabel}
                                            </td>
                                            <td className="py-2 px-4 text-right font-mono text-slate-200 tabular-nums">
                                              {formatPtBrNumber(info.qty)}
                                            </td>
                                          </tr>
                                        );
                                      })}

                                    {/* SUBIDA / RUA e demais posições transitórias com PLT: lista todos os PLTs com Origem C1- (corte pela Coluna S) e expansão de ILPNs */}
                                    {!isDirectIlpnMode &&
                                      visiblePltEntries.map(([pltCode, pltQty], cIdx) => {
                                        const pltRowKey = `${rec.normalizedCode}__${rec.dateKey}__${pltCode}`;
                                        const childIlpnMap = rec.pltIlpns[pltCode] || {};
                                        const allChildIlpns = Object.entries(childIlpnMap);
                                        const pltOrigin = resolvePltOrigin(
                                          pltCode,
                                          childIlpnMap,
                                          recCutoffIso
                                        );
                                        const pltRua = resolvePickingRua(
                                          isPickingC1KardexEnabled ? pltOrigin?.position : undefined,
                                          rec.normalizedCode
                                        );
                                        const pltRowMeta = resolveUiRowMeta(rec, pltCode);
                                        const hasChildIlpns =
                                          isPickingC1KardexEnabled && allChildIlpns.length > 0;

                                        const pltMatchesSelf =
                                          pltCode.toLowerCase().includes(q) ||
                                          formatC1OriginText(pltOrigin).toLowerCase().includes(q) ||
                                          pltRua.toLowerCase().includes(q) ||
                                          listMatchesQuery(pltRowMeta.commodities, q) ||
                                          listMatchesQuery(pltRowMeta.departments, q);

                                        const queryMatchesChildIlpn =
                                          Boolean(q) &&
                                          hasChildIlpns &&
                                          !dateRowMatchesDirectly &&
                                          !pltMatchesSelf;

                                        const isExpanded =
                                          hasChildIlpns &&
                                          (Boolean(expandedPltKeys[pltRowKey]) || queryMatchesChildIlpn);

                                        const visibleChildIlpns =
                                          !q || dateRowMatchesDirectly || pltMatchesSelf
                                            ? allChildIlpns
                                            : allChildIlpns.filter(([ilpnCode]) => {
                                                if (ilpnCode.toLowerCase().includes(q)) return true;
                                                const childRowMeta = resolveUiRowMeta(
                                                  rec,
                                                  pltCode,
                                                  ilpnCode
                                                );
                                                if (
                                                  listMatchesQuery(childRowMeta.commodities, q) ||
                                                  listMatchesQuery(childRowMeta.departments, q)
                                                ) {
                                                  return true;
                                                }
                                                const ilpnRes = resolveIlpnKardex(
                                                  ilpnCode,
                                                  pltCode,
                                                  recCutoffIso
                                                );
                                                if (
                                                  resolvePickingRua(
                                                    (ilpnRes.origin || pltOrigin)?.position,
                                                    rec.normalizedCode
                                                  )
                                                    .toLowerCase()
                                                    .includes(q)
                                                ) {
                                                  return true;
                                                }
                                                return formatC1OriginText(ilpnRes.origin)
                                                  .toLowerCase()
                                                  .includes(q);
                                              });

                                        return (
                                          <React.Fragment
                                            key={`${rec.rowNumber}-${rec.normalizedCode}-${rec.dateKey}-plt-${pltCode}-${cIdx}`}
                                          >
                                            <tr className="hover:bg-white/[0.04] transition-colors bg-white/[0.01]">
                                              <td className="py-2 px-4 pl-12 font-mono text-slate-400">
                                                {hasChildIlpns ? (
                                                  <button
                                                    type="button"
                                                    onClick={() =>
                                                      setExpandedPltKeys((prev) => ({
                                                        ...prev,
                                                        [pltRowKey]: !prev[pltRowKey],
                                                      }))
                                                    }
                                                    className="inline-flex items-center gap-1.5 text-left text-slate-300 hover:text-white transition-colors cursor-pointer"
                                                    title="Expandir / recolher ILPNs deste PLT"
                                                  >
                                                    {isExpanded ? (
                                                      <ChevronDown className="h-3.5 w-3.5 text-cyan-400 shrink-0" />
                                                    ) : (
                                                      <ChevronRight className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                                                    )}
                                                    <span>{pltCode}</span>
                                                  </button>
                                                ) : (
                                                  <>
                                                    <span className="text-slate-600 mr-1.5">↳</span> {pltCode}
                                                  </>
                                                )}
                                              </td>
                                              <td className="py-2 px-4 font-mono">
                                                {hasChildIlpns ? (
                                                  <button
                                                    type="button"
                                                    onClick={() =>
                                                      setExpandedPltKeys((prev) => ({
                                                        ...prev,
                                                        [pltRowKey]: !prev[pltRowKey],
                                                      }))
                                                    }
                                                    className="inline-flex items-center gap-1 rounded border border-sky-500/30 bg-sky-500/10 px-2 py-0.5 font-mono text-[10.5px] font-medium text-sky-300 hover:bg-sky-500/20 transition-colors cursor-pointer tabular-nums"
                                                  >
                                                    {isExpanded ? (
                                                      <ChevronDown className="h-3 w-3 shrink-0" />
                                                    ) : (
                                                      <ChevronRight className="h-3 w-3 shrink-0" />
                                                    )}
                                                    <span>
                                                      {allChildIlpns.length}{' '}
                                                      {allChildIlpns.length === 1 ? 'ILPN' : 'ILPNs'}
                                                    </span>
                                                  </button>
                                                ) : (
                                                  <span className="text-slate-500">—</span>
                                                )}
                                              </td>
                                              <td className="py-2 px-4 font-mono font-medium text-slate-200">
                                                {pltCode}
                                              </td>
                                              {isPickingC1KardexEnabled && (
                                                <td className="py-2 px-4 font-mono text-xs">
                                                  {renderC1OriginCell(pltOrigin)}
                                                </td>
                                              )}
                                              <td className="py-2 px-4 font-mono text-xs">
                                                {renderRuaCell(pltRua)}
                                              </td>
                                              <td className="py-2 px-4 font-mono text-xs">
                                                {renderMetaListCell(pltRowMeta.commodities, 'amber')}
                                              </td>
                                              <td className="py-2 px-4 font-mono text-xs">
                                                {renderMetaListCell(pltRowMeta.departments, 'violet')}
                                              </td>
                                              <td className="py-2 px-4 font-mono text-slate-400">
                                                {rec.normalizedCode}
                                              </td>
                                              <td className="py-2 px-4 font-mono text-slate-400">
                                                {rec.dateLabel}
                                              </td>
                                              <td className="py-2 px-4 text-right font-mono text-slate-200 tabular-nums">
                                                {formatPtBrNumber(pltQty)}
                                              </td>
                                            </tr>

                                            {isExpanded &&
                                              visibleChildIlpns.map(([ilpnCode, ilpnQty], ciIdx) => {
                                                const ilpnRes = resolveIlpnKardex(
                                                  ilpnCode,
                                                  pltCode,
                                                  recCutoffIso
                                                );
                                                const childOrigin = ilpnRes.origin || pltOrigin;
                                                const childRua = resolvePickingRua(
                                                  isPickingC1KardexEnabled
                                                    ? childOrigin?.position
                                                    : undefined,
                                                  rec.normalizedCode
                                                );
                                                const childRowMeta = resolveUiRowMeta(
                                                  rec,
                                                  pltCode,
                                                  ilpnCode
                                                );
                                                return (
                                                  <tr
                                                    key={`${pltRowKey}-ilpn-${ilpnCode}-${ciIdx}`}
                                                    className="bg-sky-500/[0.03] hover:bg-sky-500/[0.06] transition-colors"
                                                  >
                                                    <td className="py-1.5 px-4 pl-20 font-mono text-[11.5px] text-slate-400">
                                                      <span className="text-sky-500/70 mr-1.5">↳</span>
                                                      {ilpnCode}
                                                    </td>
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px] font-medium text-sky-200">
                                                      {ilpnCode}
                                                    </td>
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px] text-slate-500">
                                                      {pltCode}
                                                    </td>
                                                    {isPickingC1KardexEnabled && (
                                                      <td className="py-1.5 px-4 font-mono text-[11.5px]">
                                                        {renderC1OriginCell(childOrigin)}
                                                      </td>
                                                    )}
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px]">
                                                      {renderRuaCell(childRua, true)}
                                                    </td>
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px]">
                                                      {renderMetaListCell(
                                                        childRowMeta.commodities,
                                                        'amber',
                                                        true
                                                      )}
                                                    </td>
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px]">
                                                      {renderMetaListCell(
                                                        childRowMeta.departments,
                                                        'violet',
                                                        true
                                                      )}
                                                    </td>
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px] text-slate-500">
                                                      {rec.normalizedCode}
                                                    </td>
                                                    <td className="py-1.5 px-4 font-mono text-[11.5px] text-slate-500">
                                                      {rec.dateLabel}
                                                    </td>
                                                    <td className="py-1.5 px-4 text-right font-mono text-[11.5px] text-sky-100 tabular-nums">
                                                      {formatPtBrNumber(ilpnQty)}
                                                    </td>
                                                  </tr>
                                                );
                                              })}
                                          </React.Fragment>
                                        );
                                      })}

                                    {!isDirectIlpnMode &&
                                      visibleOrphanIlpnEntries.map(([ilpnCode, info], oIdx) => {
                                        const resolved = resolveIlpnKardex(
                                          ilpnCode,
                                          info.plt,
                                          recCutoffIso
                                        );
                                        const orphanRua = resolvePickingRua(
                                          resolved.origin?.position,
                                          rec.normalizedCode
                                        );
                                        const orphanRowMeta = resolveUiRowMeta(
                                          rec,
                                          resolved.plt,
                                          ilpnCode
                                        );
                                        return (
                                          <tr
                                            key={`${rec.rowNumber}-${rec.normalizedCode}-${rec.dateKey}-orphan-ilpn-${ilpnCode}-${oIdx}`}
                                            className="hover:bg-white/[0.04] transition-colors bg-white/[0.01]"
                                          >
                                            <td className="py-2 px-4 pl-12 font-mono text-slate-400">
                                              <span className="text-slate-600 mr-1.5">↳</span> {ilpnCode}
                                            </td>
                                            <td className="py-2 px-4 font-mono font-medium text-sky-200">
                                              {ilpnCode}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-slate-200">
                                              {resolved.plt ? (
                                                <span className="font-medium text-cyan-200">
                                                  {resolved.plt}
                                                </span>
                                              ) : (
                                                <span className="text-slate-500">—</span>
                                              )}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderC1OriginCell(resolved.origin)}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderRuaCell(orphanRua)}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderMetaListCell(orphanRowMeta.commodities, 'amber')}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-xs">
                                              {renderMetaListCell(orphanRowMeta.departments, 'violet')}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-slate-400">
                                              {rec.normalizedCode}
                                            </td>
                                            <td className="py-2 px-4 font-mono text-slate-400">
                                              {rec.dateLabel}
                                            </td>
                                            <td className="py-2 px-4 text-right font-mono text-slate-200 tabular-nums">
                                              {formatPtBrNumber(info.qty)}
                                            </td>
                                          </tr>
                                        );
                                      })}
                                  </React.Fragment>
                                );
                              })}
                            </React.Fragment>
                          );
                        })}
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
