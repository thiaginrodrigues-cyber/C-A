import React, { useEffect, useId, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { AlertTriangle, ArrowRight, Clock, Eye, Search, Settings2, ShieldAlert, Upload, X } from 'lucide-react';
import * as XLSX from 'xlsx';
import type {
  CriteriaConfig,
  GeneralStockFileRecord,
  GlobalFilterState,
  SavedSnapshot,
  SheetColumnInfo,
  TransientExtractionResult,
  TransientFamily,
  TransientRecord,
} from '../types/warehouse';
import {
  classifyTransientPosition,
  detectIlpnAndPltColumns,
  formatPtBrNumber,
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
  getSnapshotFinalDateKey,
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
}) => {
  const uid = useId();
  const [highlightedCode, setHighlightedCode] = useState<string | null>(null);
  const [selectedTier, setSelectedTier] = useState<'ALL' | ActiveTimeAlertTier>('ALL');
  const [auditLocation, setAuditLocation] = useState<LocationCardItem | null>(null);
  const [auditDateFilter, setAuditDateFilter] = useState<string>('ALL');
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

  const openTierModal = (tierKey: ActiveTimeAlertTier) => {
    setTierModalSearch('');
    setTierModalLocFilter('ALL');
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

  const {
    orderedSnapshots,
    baselineSnap,
    effectiveAfterSnap,
    postBaselineSnapshots,
  } = useMemo(
    () =>
      resolveComparisonSnapshots(
        snapshots,
        baselineSnapshotId,
        afterSnapshotId,
        customAfterId
      ),
    [snapshots, baselineSnapshotId, afterSnapshotId, customAfterId]
  );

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
  const isSectorMode =
    moduleKind === 'recebimento' ||
    moduleKind === 'expedicao' ||
    criteria.positionMatchMode === 'all_positions';
  const sectorLabelUpper =
    moduleKind === 'recebimento'
      ? 'RECEBIMENTO'
      : moduleKind === 'expedicao'
        ? 'EXPEDIÇÃO'
        : 'SETOR';
  const cutoffShort = isSectorMode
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
      quantity: number;
      plts: Record<string, number>;
      pltCount: number;
      color: string;
      sharePct: number;
    }
    const isValidPltString = (val: string | undefined | null): val is string => {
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
            quantity: number;
            plts: Record<string, number>;
          }
        >;
      }
    > = {
      decision_48h: { qty: 0, rowCount: 0, locationMap: new Map(), dateLocMap: new Map() },
      critical_7d: { qty: 0, rowCount: 0, locationMap: new Map(), dateLocMap: new Map() },
      adjustable_over_7d: { qty: 0, rowCount: 0, locationMap: new Map(), dateLocMap: new Map() },
    };
    let totalQty = 0;

    let sourceRecords: Array<{
      rowNumber: number;
      rawPosition: string;
      normalizedCode: string;
      family: TransientFamily;
      ilpn?: string;
      plt?: string;
      plts?: Record<string, number>;
      dateKey: string;
      dateLabel: string;
      dateSortValue: number;
      isCalendarDate: boolean;
      quantity: number;
    }> = [];

    if (moduleKind === 'picking') {
      if (generalStockFiles && generalStockFiles.length > 0) {
        const report = generalStockFiles[generalStockFiles.length - 1];
        if (report) {
          const sheet = report.workbook?.sheets[report.selectedSheetIndex ?? 0] || report.workbook?.sheets[0];
          if (sheet && sheet.rows && sheet.rows.length > 0) {
            const startRow = sheet.hasDetectedHeader ? 1 : 0;
            const fallbackIso = getReportDefaultIsoDate(report) || report.detectedDate || '2026-12-07';
            const fallbackLabel = formatIsoDatePtBr(fallbackIso);

            const { ilpnIdx, pltIdx } = detectIlpnAndPltColumns(sheet);

            for (let r = startRow; r < sheet.rows.length; r++) {
              const row = sheet.rows[r];
              if (!row || row.every((c) => (c?.formatted ?? '').trim() === '')) continue;
              const rawPos = (row[2]?.formatted || String(row[2]?.raw ?? '')).trim(); // Column C = Location ID
              if (!rawPos) continue;

              const normUpper = rawPos.toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
              if (/^C[1-5]/.test(normUpper)) continue; // exclude C1-C5

              const classification = classifyTransientPosition(rawPos);
              if (!classification || !['PICSHORT', 'SUBIDA', 'RUA'].includes(classification.family)) {
                continue;
              }

              const qty = parseFlexibleNumber(row[11]?.raw ?? row[11]?.formatted ?? 0, true); // Column L = On Hand
              if (qty < 0) continue;

              const ilpnCell = row[ilpnIdx];
              const pltCell = row[pltIdx];

              let ilpn = (ilpnCell?.formatted || String(ilpnCell?.raw ?? '')).trim();
              if (!ilpn || ilpn === '-' || ilpn === '') {
                for (let c = 0; c < row.length; c++) {
                  if (c === pltIdx) continue;
                  const val = (row[c]?.formatted || String(row[c]?.raw ?? '')).trim();
                  if (/^i?LPN/i.test(val)) {
                    ilpn = val;
                    break;
                  }
                }
              }

              const finalIlpn = ilpn && ilpn !== '-' ? ilpn : undefined;
              const finalPlt = normalizePltCode(pltCell) ?? undefined;

              let dateKey = fallbackIso;
              let dateLabel = fallbackLabel;
              let isCalendarDate = /^\d{4}-\d{2}-\d{2}$/.test(fallbackIso);

              const dateCell = row[18]; // Column S
              const parsedColS = parseFlexibleDate(dateCell);
              if (parsedColS.isCalendarDate) {
                dateKey = parsedColS.key;
                dateLabel = parsedColS.label;
                isCalendarDate = true;
              } else {
                for (let c = 0; c < row.length; c++) {
                  const cell = row[c];
                  const parsed = parseFlexibleDate(cell);
                  if (parsed.isCalendarDate) {
                    dateKey = parsed.key;
                    dateLabel = parsed.label;
                    isCalendarDate = true;
                    break;
                  }
                }
              }

              const dateSortValue = Number(dateKey.replace(/-/g, '')) || 0;

              sourceRecords.push({
                rowNumber: r + 1,
                rawPosition: rawPos,
                normalizedCode: classification.normalizedCode,
                family: classification.family,
                ilpn: finalIlpn,
                plt: finalPlt,
                dateKey,
                dateLabel,
                dateSortValue,
                isCalendarDate,
                quantity: qty,
              });
            }
          }
        }
      }

      if (sourceRecords.length === 0) {
        sourceRecords = scopedActiveRecords;
      }
    } else {
      sourceRecords = scopedActiveRecords;
    }

    // Varredura completa (100% das linhas): agrupa por Local (Coluna C) + Data (Coluna S)
    // e acumula TODOS os PLTs distintos da Coluna P (Parent LPN ID) em plts: Record<string, number>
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
          rawPosition: (rec.rawPosition || '').trim() || rec.normalizedCode,
          normalizedCode: rec.normalizedCode,
          family: rec.family,
          dateKey: rec.dateKey,
          dateLabel: rec.dateLabel,
          dateSortValue: rec.dateSortValue,
          quantity: 0,
          plts: {},
        };
        b.dateLocMap.set(dlKey, dlExisting);
      }

      dlExisting.quantity += rec.quantity;
      if (rec.rowNumber < dlExisting.rowNumber) {
        dlExisting.rowNumber = rec.rowNumber;
      }

      if (rec.plts && typeof rec.plts === 'object') {
        for (const [codigoPLT, qtdPlt] of Object.entries(rec.plts)) {
          if (!isValidPltString(codigoPLT)) continue;
          const cleanCode = codigoPLT.trim();
          dlExisting.plts[cleanCode] = (dlExisting.plts[cleanCode] || 0) + (Number.isFinite(qtdPlt) ? qtdPlt : 0);
        }
      } else if (isValidPltString(rec.plt)) {
        const codigoPLT = rec.plt.trim();
        dlExisting.plts[codigoPLT] = (dlExisting.plts[codigoPLT] || 0) + rec.quantity;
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
          for (const [code, pQty] of sortedEntries) {
            sortedPlts[code] = pQty;
          }

          return {
            rowNumber: dl.rowNumber,
            rawPosition: dl.rawPosition,
            normalizedCode: dl.normalizedCode,
            family: dl.family,
            dateKey: dl.dateKey,
            dateLabel: dl.dateLabel,
            dateSortValue: dl.dateSortValue,
            quantity: dl.quantity,
            plts: sortedPlts,
            pltCount: sortedEntries.length,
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
  }, [scopedActiveRecords, generalStockFiles, moduleKind]);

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

  const filteredAuditRecords = useMemo(() => {
    if (!auditLocation) return [];
    if (auditDateFilter === 'ALL') return auditLocation.records;
    return auditLocation.records.filter((r) => r.dateKey === auditDateFilter);
  }, [auditLocation, auditDateFilter]);

  const isSorterMode = criteria.positionMatchMode === 'empty_col_c';
  const canEditSectorCols =
    isSectorMode &&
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
                  : isSectorMode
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
          ) : isSectorMode ? (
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
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 items-start">
          {/* Left Column: LOCAIS ACOMPANHADOS */}
          <div className="space-y-3 lg:col-span-4">
            <div className="px-1">
              <div
                className="font-mono text-xs font-semibold tracking-wider"
                style={{ color: accentSoftHex }}
              >
                LOCAIS ACOMPANHADOS
              </div>
            </div>

            <div className="space-y-3">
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
                    className={`glow-card group cursor-pointer rounded-2xl border px-4 py-3.5 backdrop-blur-md transition-colors ${
                      isHighlighted
                        ? 'border-blue-500/70 bg-[#151A24]/75'
                        : 'border-white/[0.08] bg-[#101217]/55 hover:border-white/[0.22]'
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
                            setAuditLocation(loc);
                          }}
                          title="Ver detalhamento por data e linhas originais"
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
          <div className="lg:col-span-8">
            <StackedTrendChart
              buckets={dailyBuckets}
              weeklyBuckets={weeklyBuckets}
              locations={locationSeries}
              highlightedCode={highlightedCode}
              onSelectLocation={setHighlightedCode}
              accentHex={accentHex}
              accentSoftHex={accentSoftHex}
            />
          </div>
        </div>
      )}

      {/* Raw Excel Rows Audit Modal/Drawer */}
      {auditLocation && (
        <div
          className="fixed inset-0 z-50 flex justify-end bg-black/60 backdrop-blur-[2px]"
          onClick={() => setAuditLocation(null)}
        >
          <div
            className="flex h-full w-full max-w-2xl flex-col border-l border-white/10 bg-[#101217] text-slate-100 shadow-2xl"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between gap-4 border-b border-white/10 px-6 py-4">
              <div>
                <p className="text-xs text-slate-400">
                  Registros Originais · Grupo {auditLocation.family}
                </p>
                <h3 className="mt-0.5 flex items-center gap-2 font-mono text-lg font-semibold text-white">
                  <span
                    className="inline-block h-2.5 w-2.5 rounded-full"
                    style={{ backgroundColor: auditLocation.color }}
                  />
                  {auditLocation.code}
                </h3>
              </div>

              <div className="flex items-center gap-2.5">
                <DateMultiPicker
                  mode="single"
                  align="right"
                  allLabel={`Todas (${days.length})`}
                  availableDays={days}
                  selectedDateKeys={auditDateFilter === 'ALL' ? [] : [auditDateFilter]}
                  onChange={(keys) => setAuditDateFilter(keys[0] || 'ALL')}
                  accentHex={accentHex}
                />
                <button
                  type="button"
                  onClick={() => setAuditLocation(null)}
                  className="flex h-9 w-9 items-center justify-center rounded-lg border border-white/10 text-slate-400 hover:bg-white/10 hover:text-white"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-auto p-6">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-white/10 text-slate-400">
                    <th className="py-2 pr-3 font-medium">Linha</th>
                    <th className="py-2 px-3 font-medium">Posição</th>
                    <th className="py-2 px-3 font-medium">Dia</th>
                    <th className="py-2 px-3 text-right font-medium">Qtd</th>
                    {columns.slice(0, 3).map((col) => (
                      <th key={col.letter} className="py-2 pl-3 font-medium">
                        {col.header || col.letter}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-white/[0.06]">
                  {filteredAuditRecords.slice(0, 300).map((rec, idx) => (
                    <tr key={`${rec.rowNumber}-${idx}`} className="hover:bg-white/[0.04]">
                      <td className="py-2 pr-3 font-mono text-slate-500 tabular-nums">
                        #{rec.rowNumber}
                      </td>
                      <td className="py-2 px-3 font-mono font-medium text-white">
                        {rec.rawPosition}
                      </td>
                      <td className="py-2 px-3 font-mono text-slate-300">{rec.dateLabel}</td>
                      <td className="py-2 px-3 text-right font-mono font-semibold text-white tabular-nums">
                        {formatPtBrNumber(rec.quantity)}
                      </td>
                      {columns.slice(0, 3).map((col) => (
                        <td
                          key={col.letter}
                          className="max-w-[140px] truncate py-2 pl-3 text-slate-400"
                          title={rec.rawRow[col.index]?.formatted || ''}
                        >
                          {rec.rawRow[col.index]?.formatted || '—'}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
              {filteredAuditRecords.length > 300 && (
                <p className="mt-4 text-center font-mono text-xs text-slate-500">
                  Exibindo as primeiras 300 linhas de {formatPtBrNumber(filteredAuditRecords.length)}. Filtre por uma data acima para refinar.
                </p>
              )}
            </div>
          </div>
        </div>
      )}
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

          const q = tierModalSearch.trim().toLowerCase();
          const recordMatchesQuery = (rec: (typeof tierRecords)[number]) => {
            if (!q) return true;
            if (
              rec.rawPosition.toLowerCase().includes(q) ||
              rec.normalizedCode.toLowerCase().includes(q) ||
              rec.dateLabel.toLowerCase().includes(q)
            ) {
              return true;
            }
            return Object.keys(rec.plts).some((pltCode) => pltCode.toLowerCase().includes(q));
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
                      placeholder="Buscar posição, PLT, local ou data..."
                      className="h-9 w-64 rounded-lg border border-white/[0.1] bg-white/[0.04] pl-8 pr-8 text-xs text-white placeholder:text-slate-500 focus:border-white/25 focus:outline-none sm:w-72"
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
                    onClick={() => {
                      const exportRows: Record<string, string | number>[] = [];
                      tierGroups
                        .filter((grp) => tierModalLocFilter === 'ALL' || tierModalLocFilter === grp.code)
                        .forEach((grp) => {
                          exportRows.push({
                            'Posição / Local': grp.code,
                            'ILPN': '—',
                            'PLT': '—',
                            'Local': grp.code,
                            'Data': '—',
                            'Quantidade': grp.qty,
                            '% no Prazo': Number(grp.sharePct.toFixed(2)),
                          });
                          tierRecords
                            .filter((r) => r.normalizedCode === grp.code)
                            .forEach((rec) => {
                              const pltEntries = Object.entries(rec.plts);
                              exportRows.push({
                                'Posição / Local': `#${rec.rowNumber} ${rec.rawPosition}`,
                                'ILPN': '—',
                                'PLT':
                                  pltEntries.length > 0
                                    ? `${pltEntries.length} ${pltEntries.length === 1 ? 'PLT' : 'PLTs'}`
                                    : '—',
                                'Local': rec.normalizedCode,
                                'Data': rec.dateLabel,
                                'Quantidade': rec.quantity,
                                '% no Prazo': '',
                              });
                              pltEntries.forEach(([pltCode, pltQty]) => {
                                exportRows.push({
                                  'Posição / Local': `↳ ${pltCode}`,
                                  'ILPN': '—',
                                  'PLT': pltCode,
                                  'Local': rec.normalizedCode,
                                  'Data': rec.dateLabel,
                                  'Quantidade': pltQty,
                                  '% no Prazo': '',
                                });
                              });
                            });
                        });
                      const worksheet = XLSX.utils.json_to_sheet(exportRows);
                      const workbook = XLSX.utils.book_new();
                      XLSX.utils.book_append_sheet(workbook, worksheet, `Alerta_${tierKey}`);
                      XLSX.writeFile(workbook, `alerta_${tierKey}_hierarquico_${new Date().toISOString().slice(0, 10)}.xlsx`);
                    }}
                    className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-white/15 bg-white/[0.05] px-3.5 text-xs font-medium text-slate-200 transition-colors hover:bg-white/[0.12] hover:text-white whitespace-nowrap shrink-0"
                  >
                    <span>Exportar Excel</span>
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
                                      ({locRecords.length} {locRecords.length === 1 ? 'data' : 'datas'} · {groupPltCount}{' '}
                                      {groupPltCount === 1 ? 'PLT' : 'PLTs'})
                                    </span>
                                  </span>
                                </td>
                                <td className="py-3 px-4 text-slate-400">—</td>
                                <td className="py-3 px-4 text-slate-400">
                                  {groupPltCount > 0 ? (
                                    <span className="inline-flex items-center rounded border border-white/15 bg-white/[0.06] px-2 py-0.5 font-mono text-[11px] font-semibold text-slate-200 tabular-nums">
                                      {groupPltCount} {groupPltCount === 1 ? 'PLT' : 'PLTs'}
                                    </span>
                                  ) : (
                                    '—'
                                  )}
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
                                const allPltEntries = Object.entries(rec.plts);
                                const dateRowMatchesDirectly =
                                  !q ||
                                  rec.rawPosition.toLowerCase().includes(q) ||
                                  rec.normalizedCode.toLowerCase().includes(q) ||
                                  rec.dateLabel.toLowerCase().includes(q);
                                const visiblePltEntries = dateRowMatchesDirectly
                                  ? allPltEntries
                                  : allPltEntries.filter(([pltCode]) =>
                                      pltCode.toLowerCase().includes(q)
                                    );
                                const totalPltsForDate = allPltEntries.length;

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
                                      </td>
                                      <td className="py-2.5 px-4 font-mono text-slate-500">—</td>
                                      <td className="py-2.5 px-4 font-mono">
                                        {totalPltsForDate > 0 ? (
                                          <span className="inline-flex items-center rounded border border-cyan-500/30 bg-cyan-500/10 px-2 py-0.5 font-mono text-[11px] font-semibold text-cyan-300 tabular-nums">
                                            {totalPltsForDate} {totalPltsForDate === 1 ? 'PLT' : 'PLTs'}
                                          </span>
                                        ) : (
                                          <span className="text-slate-500">—</span>
                                        )}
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
                                    {visiblePltEntries.map(([pltCode, pltQty], cIdx) => (
                                      <tr
                                        key={`${rec.rowNumber}-${rec.normalizedCode}-${rec.dateKey}-plt-${pltCode}-${cIdx}`}
                                        className="hover:bg-white/[0.04] transition-colors bg-white/[0.01]"
                                      >
                                        <td className="py-2 px-4 pl-12 font-mono text-slate-400">
                                          <span className="text-slate-600 mr-1.5">↳</span> {pltCode}
                                        </td>
                                        <td className="py-2 px-4 font-mono text-slate-500">—</td>
                                        <td className="py-2 px-4 font-mono font-medium text-slate-200">
                                          {pltCode}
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
                                    ))}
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
