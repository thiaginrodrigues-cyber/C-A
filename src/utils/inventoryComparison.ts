import type {
  GlobalFilterState,
  SavedSnapshot,
  TransientExtractionResult,
  TransientFamily,
  TransientRecord,
} from '../types/warehouse';
import { extractTransientData, filterExtractionResult } from './excelParser';
import { getLocationColor } from './locationColors';
import {
  deduplicateSnapshotsByReportDate,
  detectIsoDateFromFilename,
  findBaselineSnapshot,
  formatIsoDatePtBr,
  getBaselineCutoffDateKey,
  getSnapshotCutoffDateKey,
  getSnapshotFinalDateKey,
  getSnapshotReportDateKey,
  isBaseline1311Snapshot,
  isPicking1311Baseline,
  subtractDaysIso,
} from './snapshotStorage';

export type CompareScope = 'until_13' | 'after_13' | 'before_and_after';

export interface ComparePositionRow {
  id: string;
  positionLabel: string;
  family: TransientFamily;
  baseQty: number;
  beforeQty: number;
  afterQty: number;
  recoveredQty: number;
  addedQty: number;
  delta: number;
  statusText: string;
}

export interface DateGroup {
  dateKey: string;
  dateLabel: string;
  dateSortValue: number;
  totalBase: number;
  totalBefore: number;
  totalAfter: number;
  totalRecovered: number;
  totalAdded: number;
  delta: number;
  positions: ComparePositionRow[];
}

export interface OriginDatePositionDetail {
  code: string;
  family: TransientFamily;
  prevQty: number;
  currQty: number;
  deltaQty: number;
}

export interface OriginDateBreakdown {
  dateKey: string;
  dateLabel: string;
  shortDate: string;
  sortValue: number;
  isAfter13: boolean;
  baseQty: number;
  prevQty: number;
  currQty: number;
  recoveredQty: number;
  addedQty: number;
  positions: OriginDatePositionDetail[];
}

export interface DailyHistoryRow {
  snapshot: SavedSnapshot;
  isBaseline: boolean;
  finalDateKey: string;
  finalDateLabel: string;
  finalShortDate: string;
  fileDateBaseQty: number;
  recoveredBefore13: number;
  recoveredAfter13: number;
  totalRecoveredStep: number;
  addedStep: number;
  pendingBefore13: number;
  pendingAfter13: number;
  pendingBeforeTotal: number;
  pendingTotal: number;
  dateBreakdowns: OriginDateBreakdown[];
}

export interface AccumulatedOriginSummary {
  dateKey: string;
  dateLabel: string;
  shortDate: string;
  sortValue: number;
  isAfter13: boolean;
  initialQty: number;
  totalRecovered: number;
  totalAdded: number;
  prevPending: number;
  latestPending: number;
}

export interface CompareBreakdownItem {
  code: string;
  color: string;
  value: number;
}

export interface CompareSummaryStats {
  totalBase: number;
  totalBefore: number;
  totalAfter: number;
  totalRecovered: number;
  totalAdded: number;
  recoveredBreakdown: CompareBreakdownItem[];
  addedBreakdown: CompareBreakdownItem[];
}

export function formatSnapShortDate(snap: SavedSnapshot | null): string {
  if (!snap) return '—';
  if (
    snap.criteria?.positionMatchMode !== 'all_positions' &&
    isBaseline1311Snapshot(snap)
  ) {
    return '13/11';
  }
  const finalIso = getSnapshotFinalDateKey(snap);
  const br = formatIsoDatePtBr(finalIso);
  if (br.length >= 5) return br.slice(0, 5);
  const fromName = detectIsoDateFromFilename(snap.workbook.fileName);
  const iso = fromName || snap.extractedDate;
  const fallbackBr = formatIsoDatePtBr(iso);
  return fallbackBr.length >= 5 ? fallbackBr.slice(0, 5) : snap.label;
}

export function applyOngoingDayCutoff(
  ext: TransientExtractionResult,
  snap: SavedSnapshot
): TransientExtractionResult {
  const isBase = isPicking1311Baseline(snap);

  if (isBase) {
    // Baseline 13/11 keeps all records up to its 13/11 anchor date and is never zeroed out
    const baselineInclusiveCutoff = getBaselineCutoffDateKey(snap);
    const hasRecordsAfterBaseline = ext.days.some(
      (d) => d.isCalendarDate && d.key > baselineInclusiveCutoff
    );
    if (!hasRecordsAfterBaseline) return ext;
    const keptRecords = ext.records.filter(
      (r) => !r.isCalendarDate || r.dateKey <= baselineInclusiveCutoff
    );
    if (keptRecords.length === 0) return ext;
    return {
      ...ext,
      records: keptRecords,
      days: ext.days.filter((d) => !d.isCalendarDate || d.key <= baselineInclusiveCutoff),
    };
  }

  // Always compute D-1 inclusive cutoff as Data do Relatório - 1 dia (e.g. 05.12 -> 04/12/2026)
  const reportDateIso = getSnapshotReportDateKey(snap);
  const inclusiveCutoffIso =
    getSnapshotCutoffDateKey(snap) || subtractDaysIso(reportDateIso, 1);

  const needsFilter = ext.days.some(
    (d) => d.isCalendarDate && d.key > inclusiveCutoffIso
  );
  if (!needsFilter) return ext;

  const filteredRecords = ext.records.filter(
    (r) => !r.isCalendarDate || r.dateKey <= inclusiveCutoffIso
  );
  // Protect sector initial baseline if all of its rows share the exact report date
  if (snap.isBaseline && filteredRecords.length === 0 && ext.records.length > 0) {
    return ext;
  }

  return {
    ...ext,
    records: filteredRecords,
    days: ext.days.filter((d) => !d.isCalendarDate || d.key <= inclusiveCutoffIso),
  };
}

export function extractTransientDataForSnapshot(
  snap: SavedSnapshot | null
): TransientExtractionResult | null {
  if (!snap) return null;
  const sheet =
    snap.workbook.sheets[snap.selectedSheetIndex] || snap.workbook.sheets[0];
  if (!sheet) return null;
  return applyOngoingDayCutoff(extractTransientData(sheet, snap.criteria), snap);
}

function snapshotHasRecords(snap: SavedSnapshot): boolean {
  const ext = extractTransientDataForSnapshot(snap);
  return Boolean(ext && ext.records.length > 0);
}

export function resolveComparisonSnapshots(
  snapshots: SavedSnapshot[],
  baselineSnapshotId: string,
  afterSnapshotId: string,
  customAfterId: string | null
) {
  const deduped = deduplicateSnapshotsByReportDate(snapshots);
  const nonEmpty = deduped.filter((s) => isBaseline1311Snapshot(s) || snapshotHasRecords(s));
  const orderedSnapshots = nonEmpty.length > 0 ? nonEmpty : deduped;

  const baselineSnap =
    orderedSnapshots.find((s) => s.id === baselineSnapshotId) ||
    findBaselineSnapshot(orderedSnapshots) ||
    orderedSnapshots[0] ||
    null;

  let effectiveAfterSnap: SavedSnapshot | null = null;
  if (customAfterId) {
    effectiveAfterSnap = orderedSnapshots.find((s) => s.id === customAfterId) || null;
  }
  if (!effectiveAfterSnap) {
    effectiveAfterSnap =
      orderedSnapshots.find((s) => s.id === afterSnapshotId) ||
      orderedSnapshots[orderedSnapshots.length - 1] ||
      null;
  }

  let previousSnap: SavedSnapshot | null = baselineSnap;
  if (effectiveAfterSnap) {
    const idx = orderedSnapshots.findIndex((s) => s.id === effectiveAfterSnap.id);
    if (idx > 0) previousSnap = orderedSnapshots[idx - 1] ?? baselineSnap;
  }

  const postBaselineSnapshots = orderedSnapshots.filter(
    (s) => !baselineSnap || s.id !== baselineSnap.id
  );

  return {
    orderedSnapshots,
    baselineSnap,
    effectiveAfterSnap,
    previousSnap,
    postBaselineSnapshots,
  };
}

export function extractSnapshotFiltered(
  snap: SavedSnapshot | null,
  globalFilter: GlobalFilterState
): TransientExtractionResult | null {
  const ext = extractTransientDataForSnapshot(snap);
  if (!ext) return null;
  return filterExtractionResult(ext, globalFilter);
}

/**
 * Builds the canonical BASE records for every date:
 * - Dates <= cutoffDateKey (13/11): taken from the 13/11 baseline snapshot.
 * - Dates > cutoffDateKey (14/11 onwards): for each date D, taken from the snapshot whose
 *   final Column S date equals D (taking only rows where Column S == D).
 *   For intermediate dates without a dedicated file, falls back to first appearance.
 */
export function buildBaseRecordsByOriginDate(
  orderedSnapshots: SavedSnapshot[],
  baselineSnapId: string | undefined,
  cutoffDateKey: string,
  globalFilter: GlobalFilterState,
  limitUpToSnapId?: string
): {
  baseByDateKey: Map<string, TransientRecord[]>;
  baseRecords: TransientRecord[];
} {
  if (orderedSnapshots.length === 0) {
    return { baseByDateKey: new Map(), baseRecords: [] };
  }

  let scopedSnapshots = orderedSnapshots;
  if (limitUpToSnapId) {
    const limitIdx = orderedSnapshots.findIndex((s) => s.id === limitUpToSnapId);
    if (limitIdx >= 0) {
      scopedSnapshots = orderedSnapshots.slice(0, limitIdx + 1);
    }
  }

  const baselineSnap =
    scopedSnapshots.find((s) => s.id === baselineSnapId) ||
    findBaselineSnapshot(scopedSnapshots) ||
    scopedSnapshots[0] ||
    null;

  const postBaseline = scopedSnapshots.filter(
    (s) => !baselineSnap || s.id !== baselineSnap.id
  );

  const nonEmptyPostBaseline: {
    snap: SavedSnapshot;
    snapFinalKey: string;
    ext: TransientExtractionResult;
  }[] = [];
  const snapshotFinalKeys = new Set<string>();
  for (const s of postBaseline) {
    if (!snapshotHasRecords(s)) continue;
    const snapFinalKey = getSnapshotFinalDateKey(s);
    const ext = extractSnapshotFiltered(s, globalFilter);
    if (!ext) continue;
    nonEmptyPostBaseline.push({ snap: s, snapFinalKey, ext });
    snapshotFinalKeys.add(snapFinalKey);
  }

  const baseByDateKey = new Map<string, TransientRecord[]>();

  // 1. Baseline (<= 13/11 rule)
  if (baselineSnap) {
    const baseExt = extractSnapshotFiltered(baselineSnap, globalFilter);
    if (baseExt) {
      for (const rec of baseExt.records) {
        const belongsToBase = rec.isCalendarDate ? rec.dateKey <= cutoffDateKey : true;
        if (!belongsToBase) continue;
        const bucket = baseByDateKey.get(rec.dateKey);
        if (bucket) bucket.push(rec);
        else baseByDateKey.set(rec.dateKey, [rec]);
      }
    }
  }

  // 2. Post-13/11 rule (14/11 onwards): each file's own final Column S date defines that day's total
  for (const { snapFinalKey, ext } of nonEmptyPostBaseline) {
    const finalDateRecs: TransientRecord[] = [];
    const fallbackByDate = new Map<string, TransientRecord[]>();

    for (const rec of ext.records) {
      if (!rec.isCalendarDate) continue;
      if (rec.dateKey === snapFinalKey && rec.dateKey > cutoffDateKey) {
        finalDateRecs.push(rec);
      } else if (
        rec.dateKey > cutoffDateKey &&
        !snapshotFinalKeys.has(rec.dateKey) &&
        !baseByDateKey.has(rec.dateKey)
      ) {
        const list = fallbackByDate.get(rec.dateKey);
        if (list) list.push(rec);
        else fallbackByDate.set(rec.dateKey, [rec]);
      }
    }

    if (finalDateRecs.length > 0) {
      baseByDateKey.set(snapFinalKey, finalDateRecs);
    }
    for (const [dKey, list] of fallbackByDate.entries()) {
      if (!baseByDateKey.has(dKey)) {
        baseByDateKey.set(dKey, list);
      }
    }
  }

  const baseRecords: TransientRecord[] = [];
  for (const list of baseByDateKey.values()) {
    baseRecords.push(...list);
  }
  baseRecords.sort((a, b) => {
    if (a.dateSortValue !== b.dateSortValue) return a.dateSortValue - b.dateSortValue;
    return a.normalizedCode.localeCompare(b.normalizedCode, 'pt-BR', { numeric: true });
  });

  return { baseByDateKey, baseRecords };
}

export function getScopedRecords(
  compareScope: CompareScope,
  baseRecords: TransientRecord[],
  previousExt: TransientExtractionResult | null,
  afterExt: TransientExtractionResult | null,
  cutoffDateKey: string
): {
  scopedBaseRecords: TransientRecord[];
  scopedBeforeRecords: TransientRecord[];
  scopedAfterRecords: TransientRecord[];
} {
  const isUpTo13 = (rec: TransientRecord) =>
    rec.isCalendarDate ? rec.dateKey <= cutoffDateKey : true;
  const isAfter13 = (rec: TransientRecord) =>
    rec.isCalendarDate && rec.dateKey > cutoffDateKey;

  const prevRecs = previousExt?.records || [];
  const currRecs = afterExt?.records || [];

  if (compareScope === 'until_13') {
    return {
      scopedBaseRecords: baseRecords.filter(isUpTo13),
      scopedBeforeRecords: prevRecs.filter(isUpTo13),
      scopedAfterRecords: currRecs.filter(isUpTo13),
    };
  }

  if (compareScope === 'after_13') {
    return {
      scopedBaseRecords: baseRecords.filter(isAfter13),
      scopedBeforeRecords: prevRecs.filter(isAfter13),
      scopedAfterRecords: currRecs.filter(isAfter13),
    };
  }

  return {
    scopedBaseRecords: baseRecords,
    scopedBeforeRecords: prevRecs,
    scopedAfterRecords: currRecs,
  };
}

export function computeSummaryStats(
  scopedBaseRecords: TransientRecord[],
  scopedBeforeRecords: TransientRecord[],
  scopedAfterRecords: TransientRecord[]
): CompareSummaryStats {
  const baseMap = new Map<string, number>();
  const beforeMap = new Map<string, number>();
  const afterMap = new Map<string, number>();
  const keyCodeMap = new Map<string, string>();
  const posFamilyMap = new Map<string, TransientFamily>();
  const posVolumeMap = new Map<string, number>();

  for (const rec of scopedBaseRecords) {
    const k = `${rec.dateKey}__${rec.normalizedCode}`;
    baseMap.set(k, (baseMap.get(k) || 0) + rec.quantity);
    keyCodeMap.set(k, rec.normalizedCode);
    posFamilyMap.set(rec.normalizedCode, rec.family);
    posVolumeMap.set(
      rec.normalizedCode,
      (posVolumeMap.get(rec.normalizedCode) || 0) + rec.quantity
    );
  }

  for (const rec of scopedBeforeRecords) {
    const k = `${rec.dateKey}__${rec.normalizedCode}`;
    beforeMap.set(k, (beforeMap.get(k) || 0) + rec.quantity);
    keyCodeMap.set(k, rec.normalizedCode);
    posFamilyMap.set(rec.normalizedCode, rec.family);
    posVolumeMap.set(
      rec.normalizedCode,
      (posVolumeMap.get(rec.normalizedCode) || 0) + rec.quantity
    );
  }

  for (const rec of scopedAfterRecords) {
    const k = `${rec.dateKey}__${rec.normalizedCode}`;
    afterMap.set(k, (afterMap.get(k) || 0) + rec.quantity);
    keyCodeMap.set(k, rec.normalizedCode);
    posFamilyMap.set(rec.normalizedCode, rec.family);
    posVolumeMap.set(
      rec.normalizedCode,
      (posVolumeMap.get(rec.normalizedCode) || 0) + rec.quantity
    );
  }

  let totalBase = 0;
  let totalBefore = 0;
  let totalAfter = 0;
  let totalRecovered = 0;
  let totalAdded = 0;

  const recoveredByPos = new Map<string, number>();
  const addedByPos = new Map<string, number>();

  const allKeys = new Set([...baseMap.keys(), ...beforeMap.keys(), ...afterMap.keys()]);
  for (const k of allKeys) {
    const base = baseMap.get(k) || 0;
    const b = beforeMap.get(k) || 0;
    const a = afterMap.get(k) || 0;
    const code = keyCodeMap.get(k) || k;
    totalBase += base;
    totalBefore += b;
    totalAfter += a;
    if (b > a) {
      const diff = b - a;
      totalRecovered += diff;
      recoveredByPos.set(code, (recoveredByPos.get(code) || 0) + diff);
    } else if (a > b) {
      const diff = a - b;
      totalAdded += diff;
      addedByPos.set(code, (addedByPos.get(code) || 0) + diff);
    }
  }

  const sortedCodes = Array.from(posFamilyMap.keys()).sort((a, b) => {
    const volDiff = (posVolumeMap.get(b) || 0) - (posVolumeMap.get(a) || 0);
    if (volDiff !== 0) return volDiff;
    return a.localeCompare(b, 'pt-BR', { numeric: true });
  });

  const recoveredBreakdown = sortedCodes.map((code, idx) => ({
    code,
    color: getLocationColor(code, idx, posFamilyMap.get(code)),
    value: recoveredByPos.get(code) || 0,
  }));

  const addedBreakdown = sortedCodes.map((code, idx) => ({
    code,
    color: getLocationColor(code, idx, posFamilyMap.get(code)),
    value: addedByPos.get(code) || 0,
  }));

  return {
    totalBase,
    totalBefore,
    totalAfter,
    totalRecovered,
    totalAdded,
    recoveredBreakdown,
    addedBreakdown,
  };
}

export interface OverviewReconciledStats extends CompareSummaryStats {
  recoveredUntil13: number;
  recoveredAfter13: number;
  originAfter13Entries: number;
  afterUntil13: number;
  afterAfter13: number;
}

/**
 * Computes reconciled overview KPIs across the full period from the 13/11 baseline
 * up to the selected reference snapshot so that:
 *   totalBase - totalRecovered + totalAdded === totalAfter
 * holds identically in Geral, Até 13/11, and Após 13/11.
 */
export function computeOverviewReconciledStats(
  compareScope: CompareScope,
  baselineOnlyRecords: TransientRecord[],
  originAllRecords: TransientRecord[],
  afterRecords: TransientRecord[],
  cutoffDateKey: string
): OverviewReconciledStats {
  const isUpTo13 = (rec: TransientRecord) =>
    rec.isCalendarDate ? rec.dateKey <= cutoffDateKey : true;

  const baseUntil13Map = new Map<string, number>();
  const originAfter13Map = new Map<string, number>();
  const afterMap = new Map<string, number>();
  const keyCodeMap = new Map<string, string>();
  const keyIsAfter13Map = new Map<string, boolean>();
  const posFamilyMap = new Map<string, TransientFamily>();
  const posVolumeMap = new Map<string, number>();

  const registerMeta = (rec: TransientRecord, isAfter: boolean) => {
    const k = `${rec.dateKey}__${rec.normalizedCode}`;
    keyCodeMap.set(k, rec.normalizedCode);
    keyIsAfter13Map.set(k, isAfter);
    posFamilyMap.set(rec.normalizedCode, rec.family);
    posVolumeMap.set(
      rec.normalizedCode,
      (posVolumeMap.get(rec.normalizedCode) || 0) + rec.quantity
    );
    return k;
  };

  for (const rec of baselineOnlyRecords) {
    if (!isUpTo13(rec)) continue;
    const k = registerMeta(rec, false);
    baseUntil13Map.set(k, (baseUntil13Map.get(k) || 0) + rec.quantity);
  }

  for (const rec of originAllRecords) {
    if (!rec.isCalendarDate || rec.dateKey <= cutoffDateKey) continue;
    const k = registerMeta(rec, true);
    originAfter13Map.set(k, (originAfter13Map.get(k) || 0) + rec.quantity);
  }

  for (const rec of afterRecords) {
    const isAfter = !isUpTo13(rec);
    const k = registerMeta(rec, isAfter);
    afterMap.set(k, (afterMap.get(k) || 0) + rec.quantity);
  }

  let totalBase = 0;
  let totalAfter = 0;
  let totalRecovered = 0;
  let totalAdded = 0;
  let recoveredUntil13 = 0;
  let recoveredAfter13 = 0;
  let originAfter13Entries = 0;
  let afterUntil13 = 0;
  let afterAfter13 = 0;

  const recoveredByPos = new Map<string, number>();
  const addedByPos = new Map<string, number>();

  const allKeys = new Set([
    ...baseUntil13Map.keys(),
    ...originAfter13Map.keys(),
    ...afterMap.keys(),
  ]);

  for (const k of allKeys) {
    const isAfter13Key = Boolean(keyIsAfter13Map.get(k));
    if (compareScope === 'until_13' && isAfter13Key) continue;
    if (compareScope === 'after_13' && !isAfter13Key) continue;

    const code = keyCodeMap.get(k) || k;
    const afterQty = afterMap.get(k) || 0;
    totalAfter += afterQty;

    if (!isAfter13Key) {
      const baseQty = baseUntil13Map.get(k) || 0;
      totalBase += baseQty;
      afterUntil13 += afterQty;
      if (baseQty > afterQty) {
        const diff = baseQty - afterQty;
        totalRecovered += diff;
        recoveredUntil13 += diff;
        recoveredByPos.set(code, (recoveredByPos.get(code) || 0) + diff);
      } else if (afterQty > baseQty) {
        const diff = afterQty - baseQty;
        totalAdded += diff;
        addedByPos.set(code, (addedByPos.get(code) || 0) + diff);
      }
    } else {
      // Dates > 13/11 started at 0 in the 13/11 baseline; every origin entry since 14/11 is a new piece
      const originQty = originAfter13Map.get(k) || 0;
      originAfter13Entries += originQty;
      afterAfter13 += afterQty;

      if (originQty > 0) {
        totalAdded += originQty;
        addedByPos.set(code, (addedByPos.get(code) || 0) + originQty);
      }

      if (originQty > afterQty) {
        const diff = originQty - afterQty;
        totalRecovered += diff;
        recoveredAfter13 += diff;
        recoveredByPos.set(code, (recoveredByPos.get(code) || 0) + diff);
      } else if (afterQty > originQty) {
        const diff = afterQty - originQty;
        totalAdded += diff;
        addedByPos.set(code, (addedByPos.get(code) || 0) + diff);
      }
    }
  }

  const sortedCodes = Array.from(posFamilyMap.keys()).sort((a, b) => {
    const volDiff = (posVolumeMap.get(b) || 0) - (posVolumeMap.get(a) || 0);
    if (volDiff !== 0) return volDiff;
    return a.localeCompare(b, 'pt-BR', { numeric: true });
  });

  const recoveredBreakdown = sortedCodes.map((code, idx) => ({
    code,
    color: getLocationColor(code, idx, posFamilyMap.get(code)),
    value: recoveredByPos.get(code) || 0,
  }));

  const addedBreakdown = sortedCodes.map((code, idx) => ({
    code,
    color: getLocationColor(code, idx, posFamilyMap.get(code)),
    value: addedByPos.get(code) || 0,
  }));

  return {
    totalBase,
    totalBefore: totalBase,
    totalAfter,
    totalRecovered,
    totalAdded,
    recoveredBreakdown,
    addedBreakdown,
    recoveredUntil13,
    recoveredAfter13,
    originAfter13Entries,
    afterUntil13,
    afterAfter13,
  };
}

export function computeDailyHistory(
  orderedSnapshots: SavedSnapshot[],
  baselineSnapId: string | undefined,
  cutoffDateKey: string,
  globalFilter: GlobalFilterState
) {
  if (orderedSnapshots.length === 0) {
    return {
      dailyHistoryRows: [] as DailyHistoryRow[],
      historyTotals: {
        totalBase: 0,
        recoveredBefore13: 0,
        recoveredAfter13: 0,
        totalRecovered: 0,
        addedStep: 0,
        prevPending: 0,
        latestPending: 0,
      },
      accumulatedOriginList: [] as AccumulatedOriginSummary[],
    };
  }

  const baselineSnap =
    orderedSnapshots.find((s) => s.id === baselineSnapId) ||
    findBaselineSnapshot(orderedSnapshots) ||
    orderedSnapshots[0] ||
    null;

  const baselineRawExt = baselineSnap ? extractTransientDataForSnapshot(baselineSnap) : null;
  const baselineFiltered = baselineRawExt ? filterExtractionResult(baselineRawExt, globalFilter) : null;
  const baselinePositionOnly =
    baselineRawExt && globalFilter.selectedDateKeys.length > 0
      ? filterExtractionResult(baselineRawExt, {
          selectedDateKeys: [],
          position: globalFilter.position,
        })
      : baselineFiltered;

  const sumRecs = (recs: TransientRecord[] | undefined) =>
    (recs || []).reduce((sum, r) => sum + (Number.isFinite(r.quantity) ? r.quantity : 0), 0);

  // Saldo real consolidado da BASE (13/11): nunca zera nos dias seguintes
  const filteredBaseSum = sumRecs(baselineFiltered?.records);
  const baseRealBalance =
    filteredBaseSum > 0 ? filteredBaseSum : sumRecs(baselinePositionOnly?.records);

  const { baseByDateKey } = buildBaseRecordsByOriginDate(
    orderedSnapshots,
    baselineSnapId,
    cutoffDateKey,
    globalFilter
  );

  const baseQtyByDateKey = new Map<string, number>();
  for (const [dKey, recs] of baseByDateKey.entries()) {
    let sum = 0;
    for (const r of recs) sum += r.quantity;
    baseQtyByDateKey.set(dKey, sum);
  }

  type SnapshotDateBucket = {
    dateKey: string;
    dateLabel: string;
    shortDate: string;
    sortValue: number;
    isAfter13: boolean;
    totalQty: number;
    positions: Map<string, { code: string; family: TransientFamily; qty: number }>;
  };

  const toSnapshotDateBuckets = (records: TransientRecord[]) => {
    const byOriginDate = new Map<string, SnapshotDateBucket>();
    let sumBefore13 = 0;
    let sumAfter13 = 0;

    for (const rec of records) {
      const isAfter = rec.isCalendarDate && rec.dateKey > cutoffDateKey;
      if (isAfter) sumAfter13 += rec.quantity;
      else sumBefore13 += rec.quantity;

      let bucket = byOriginDate.get(rec.dateKey);
      if (!bucket) {
        const shortDate =
          rec.dateLabel.length >= 5 && rec.isCalendarDate
            ? rec.dateLabel.slice(0, 5)
            : rec.dateLabel;
        bucket = {
          dateKey: rec.dateKey,
          dateLabel: rec.dateLabel,
          shortDate,
          sortValue: rec.dateSortValue,
          isAfter13: isAfter,
          totalQty: 0,
          positions: new Map(),
        };
        byOriginDate.set(rec.dateKey, bucket);
      }
      bucket.totalQty += rec.quantity;

      const existingPos = bucket.positions.get(rec.normalizedCode);
      if (existingPos) {
        existingPos.qty += rec.quantity;
      } else {
        bucket.positions.set(rec.normalizedCode, {
          code: rec.normalizedCode,
          family: rec.family,
          qty: rec.quantity,
        });
      }
    }
    return { byOriginDate, sumBefore13, sumAfter13 };
  };

  const computeOriginBreakdowns = (
    prevBuckets: Map<string, SnapshotDateBucket>,
    currBuckets: Map<string, SnapshotDateBucket>
  ): OriginDateBreakdown[] => {
    const allDateKeys = new Set([...prevBuckets.keys(), ...currBuckets.keys()]);
    const result: OriginDateBreakdown[] = [];

    for (const dKey of allDateKeys) {
      const prevB = prevBuckets.get(dKey);
      const currB = currBuckets.get(dKey);
      const meta = currB || prevB;
      if (!meta) continue;

      const prevTotal = prevB?.totalQty || 0;
      const currTotal = currB?.totalQty || 0;
      const isAfter13 = meta.isAfter13 || (meta.sortValue > 0 && dKey > cutoffDateKey);

      const dateRecovered = prevTotal > currTotal ? prevTotal - currTotal : 0;
      const dateAdded = currTotal > prevTotal ? currTotal - prevTotal : 0;

      if (dateRecovered === 0 && dateAdded === 0) continue;

      const allCodes = new Set([
        ...(prevB ? prevB.positions.keys() : []),
        ...(currB ? currB.positions.keys() : []),
      ]);

      const posDetails: OriginDatePositionDetail[] = [];
      for (const code of allCodes) {
        const pItem = prevB?.positions.get(code);
        const cItem = currB?.positions.get(code);
        const pQty = pItem?.qty || 0;
        const cQty = cItem?.qty || 0;
        const deltaQty = cQty - pQty;

        if (deltaQty !== 0) {
          posDetails.push({
            code,
            family: cItem?.family || pItem?.family || 'PICSHORT',
            prevQty: pQty,
            currQty: cQty,
            deltaQty,
          });
        }
      }

      posDetails.sort((a, b) => Math.abs(b.deltaQty) - Math.abs(a.deltaQty));
      result.push({
        dateKey: dKey,
        dateLabel: meta.dateLabel,
        shortDate: meta.shortDate,
        sortValue: meta.sortValue,
        isAfter13,
        baseQty: isAfter13 ? 0 : (baseQtyByDateKey.get(dKey) ?? (meta.isAfter13 ? 0 : prevTotal)),
        prevQty: prevTotal,
        currQty: currTotal,
        recoveredQty: dateRecovered,
        addedQty: dateAdded,
        positions: posDetails,
      });
    }

    result.sort((a, b) => {
      if (b.sortValue !== a.sortValue) return b.sortValue - a.sortValue;
      return b.dateLabel.localeCompare(a.dateLabel, 'pt-BR');
    });

    return result;
  };

  const rows: DailyHistoryRow[] = [];
  let prevMap: ReturnType<typeof toSnapshotDateBuckets> | null = null;
  let secondLastMap: ReturnType<typeof toSnapshotDateBuckets> | null = null;

  let accRecoveredBefore13 = 0;
  let accRecoveredAfter13 = 0;
  let accAddedStep = 0;

  const accByOrigin = new Map<string, AccumulatedOriginSummary>();

  for (let idx = 0; idx < orderedSnapshots.length; idx++) {
    const snap = orderedSnapshots[idx];
    if (!snap) continue;
    const rawExt = extractTransientDataForSnapshot(snap);
    if (idx > 0 && (!rawExt || rawExt.records.length === 0)) {
      continue;
    }
    const filtered = rawExt ? filterExtractionResult(rawExt, globalFilter) : null;
    const maps = toSnapshotDateBuckets(filtered?.records || []);
    const finalDateKey = getSnapshotFinalDateKey(snap);
    const finalDateLabel = formatIsoDatePtBr(finalDateKey);
    const finalShortDate =
      finalDateLabel.length >= 5 ? finalDateLabel.slice(0, 5) : snap.label;
    const isBase = snap.id === baselineSnapId || idx === 0;

    // Saldo real do Arquivo Base (13/11) na coluna BASE - nunca zera para 0 peças nos dias seguintes
    const fileDateBaseQty = baseRealBalance;

    if (idx === 0) {
      for (const bucket of maps.byOriginDate.values()) {
        accByOrigin.set(bucket.dateKey, {
          dateKey: bucket.dateKey,
          dateLabel: bucket.dateLabel,
          shortDate: bucket.shortDate,
          sortValue: bucket.sortValue,
          isAfter13: bucket.isAfter13,
          initialQty: bucket.isAfter13 ? 0 : (baseQtyByDateKey.get(bucket.dateKey) ?? bucket.totalQty),
          totalRecovered: 0,
          totalAdded: 0,
          prevPending: bucket.totalQty,
          latestPending: bucket.totalQty,
        });
      }
    }

    let recoveredBefore13 = 0;
    let recoveredAfter13 = 0;
    let addedStep = 0;
    let dateBreakdowns: OriginDateBreakdown[] = [];

    if (!isBase && prevMap) {
      dateBreakdowns = computeOriginBreakdowns(prevMap.byOriginDate, maps.byOriginDate);
      for (const bd of dateBreakdowns) {
        if (bd.isAfter13) {
          recoveredAfter13 += bd.recoveredQty;
        } else {
          recoveredBefore13 += bd.recoveredQty;
        }
        addedStep += bd.addedQty;

        const prevAcc = accByOrigin.get(bd.dateKey);
        if (prevAcc) {
          prevAcc.totalRecovered += bd.recoveredQty;
          prevAcc.totalAdded += bd.addedQty;
          if (!bd.isAfter13 && baseQtyByDateKey.has(bd.dateKey)) {
            prevAcc.initialQty = baseQtyByDateKey.get(bd.dateKey)!;
          }
        } else {
          accByOrigin.set(bd.dateKey, {
            dateKey: bd.dateKey,
            dateLabel: bd.dateLabel,
            shortDate: bd.shortDate,
            sortValue: bd.sortValue,
            isAfter13: bd.isAfter13,
            initialQty: bd.isAfter13 ? 0 : (baseQtyByDateKey.get(bd.dateKey) ?? bd.prevQty),
            totalRecovered: bd.recoveredQty,
            totalAdded: bd.addedQty,
            prevPending: bd.prevQty,
            latestPending: bd.currQty,
          });
        }
      }

      accRecoveredBefore13 += recoveredBefore13;
      accRecoveredAfter13 += recoveredAfter13;
      accAddedStep += addedStep;
    }

    // Pendente Antes: saldo final consolidado de como o dia anterior encerrou
    const pendingBeforeTotal = prevMap
      ? prevMap.sumBefore13 + prevMap.sumAfter13
      : baseRealBalance;
    // Pendentes Agora: saldo final consolidado de como o dia atual (até D-1) encerrou
    const pendingTotal = maps.sumBefore13 + maps.sumAfter13;

    rows.push({
      snapshot: snap,
      isBaseline: isBase,
      finalDateKey,
      finalDateLabel,
      finalShortDate,
      fileDateBaseQty,
      recoveredBefore13,
      recoveredAfter13,
      totalRecoveredStep: recoveredBefore13 + recoveredAfter13,
      addedStep,
      pendingBefore13: maps.sumBefore13,
      pendingAfter13: maps.sumAfter13,
      pendingBeforeTotal,
      pendingTotal,
      dateBreakdowns,
    });

    secondLastMap = prevMap;
    prevMap = maps;
  }

  if (prevMap) {
    for (const [dKey, summary] of accByOrigin.entries()) {
      const latestBucket = prevMap.byOriginDate.get(dKey);
      const prevBucket = secondLastMap?.byOriginDate.get(dKey);
      summary.prevPending = prevBucket ? prevBucket.totalQty : 0;
      summary.latestPending = latestBucket ? latestBucket.totalQty : 0;
    }
  }

  const accumulatedList = Array.from(accByOrigin.values())
    .filter(
      (item) =>
        item.initialQty > 0 ||
        item.totalRecovered > 0 ||
        item.totalAdded > 0 ||
        item.latestPending > 0
    )
    .sort((a, b) => {
      if (b.sortValue !== a.sortValue) return b.sortValue - a.sortValue;
      return b.dateLabel.localeCompare(a.dateLabel, 'pt-BR');
    });

  const latestRow = rows[rows.length - 1];
  return {
    dailyHistoryRows: rows,
    historyTotals: {
      totalBase: baseRealBalance,
      recoveredBefore13: accRecoveredBefore13,
      recoveredAfter13: accRecoveredAfter13,
      totalRecovered: accRecoveredBefore13 + accRecoveredAfter13,
      addedStep: accAddedStep,
      prevPending: latestRow ? latestRow.pendingBeforeTotal : baseRealBalance,
      latestPending: latestRow ? latestRow.pendingTotal : baseRealBalance,
    },
    accumulatedOriginList: accumulatedList,
  };
}

export function computeDateGroups(
  scopedBaseRecords: TransientRecord[],
  scopedBeforeRecords: TransientRecord[],
  scopedAfterRecords: TransientRecord[],
  onlyChanged: boolean,
  searchTerm: string
): DateGroup[] {
  type PosBucket = {
    positionLabel: string;
    family: TransientFamily;
    baseQty: number;
    beforeQty: number;
    afterQty: number;
  };

  type DayBucket = {
    dateKey: string;
    dateLabel: string;
    dateSortValue: number;
    positions: Map<string, PosBucket>;
  };

  const dayMap = new Map<string, DayBucket>();

  const ingest = (records: TransientRecord[], side: 'base' | 'before' | 'after') => {
    for (const rec of records) {
      let dayBucket = dayMap.get(rec.dateKey);
      if (!dayBucket) {
        dayBucket = {
          dateKey: rec.dateKey,
          dateLabel: rec.dateLabel,
          dateSortValue: rec.dateSortValue,
          positions: new Map(),
        };
        dayMap.set(rec.dateKey, dayBucket);
      }

      let posBucket = dayBucket.positions.get(rec.normalizedCode);
      if (!posBucket) {
        posBucket = {
          positionLabel: rec.normalizedCode,
          family: rec.family,
          baseQty: 0,
          beforeQty: 0,
          afterQty: 0,
        };
        dayBucket.positions.set(rec.normalizedCode, posBucket);
      }

      if (side === 'base') posBucket.baseQty += rec.quantity;
      else if (side === 'before') posBucket.beforeQty += rec.quantity;
      else posBucket.afterQty += rec.quantity;
    }
  };

  ingest(scopedBaseRecords, 'base');
  ingest(scopedBeforeRecords, 'before');
  ingest(scopedAfterRecords, 'after');

  const q = searchTerm.trim().toUpperCase();
  const groups: DateGroup[] = [];

  for (const dayBucket of dayMap.values()) {
    const dateMatches = q ? dayBucket.dateLabel.toUpperCase().includes(q) : true;
    const posRows: ComparePositionRow[] = [];

    for (const pos of dayBucket.positions.values()) {
      const delta = pos.afterQty - pos.baseQty;
      const recoveredQty = pos.baseQty > pos.afterQty ? pos.baseQty - pos.afterQty : 0;
      const addedQty = pos.afterQty > pos.baseQty ? pos.afterQty - pos.baseQty : 0;

      if (onlyChanged && delta === 0 && pos.afterQty === pos.beforeQty) continue;
      if (q && !dateMatches && !pos.positionLabel.toUpperCase().includes(q)) continue;

      let statusText = 'Mantido';
      if (pos.baseQty > 0 && pos.afterQty === 0) statusText = 'Recuperado 100%';
      else if (pos.baseQty === 0 && pos.afterQty > 0) statusText = 'Nova Peça Adicionada';
      else if (delta < 0) statusText = 'Recuperado Parcial';
      else if (delta > 0) statusText = 'Aumentou Saldo';

      posRows.push({
        id: `${dayBucket.dateKey}__${pos.positionLabel}`,
        positionLabel: pos.positionLabel,
        family: pos.family,
        baseQty: pos.baseQty,
        beforeQty: pos.beforeQty,
        afterQty: pos.afterQty,
        recoveredQty,
        addedQty,
        delta,
        statusText,
      });
    }

    if (posRows.length === 0) continue;

    posRows.sort((a, b) =>
      a.positionLabel.localeCompare(b.positionLabel, 'pt-BR', { numeric: true })
    );

    let totalBase = 0;
    let totalBefore = 0;
    let totalAfter = 0;
    let totalRecovered = 0;
    let totalAdded = 0;
    for (const r of posRows) {
      totalBase += r.baseQty;
      totalBefore += r.beforeQty;
      totalAfter += r.afterQty;
      totalRecovered += r.recoveredQty;
      totalAdded += r.addedQty;
    }

    groups.push({
      dateKey: dayBucket.dateKey,
      dateLabel: dayBucket.dateLabel,
      dateSortValue: dayBucket.dateSortValue,
      totalBase,
      totalBefore,
      totalAfter,
      totalRecovered,
      totalAdded,
      delta: totalAfter - totalBase,
      positions: posRows,
    });
  }

  groups.sort((a, b) => {
    if (a.dateSortValue !== b.dateSortValue) return a.dateSortValue - b.dateSortValue;
    return a.dateLabel.localeCompare(b.dateLabel, 'pt-BR');
  });

  return groups;
}
