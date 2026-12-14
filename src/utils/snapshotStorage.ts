import type {
  C1KardexFileRecord,
  CriteriaConfig,
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
  ParsedSheetData,
  SavedSnapshot,
  SorterSavedSnapshot,
} from '../types/warehouse';
import {
  colLetterToIndex,
  compactSheetForInventory,
  extractC1HistoryIndexFromSheet,
  extractTransientData,
  parseFlexibleDate,
} from './excelParser';

export type SnapshotNamespace = 'picking' | 'sorter' | 'recebimento' | 'expedicao';

const PICKING_DB_NAME = 'transitolog_snapshots_db';
const SORTER_DB_NAME = 'transitolog_sorter_snapshots_db';
const RECEBIMENTO_DB_NAME = 'transitolog_recebimento_snapshots_db';
const EXPEDICAO_DB_NAME = 'transitolog_expedicao_snapshots_db';
const DB_VERSION = 1;
const STORE_NAME = 'snapshots';

function openDb(namespace: SnapshotNamespace = 'picking'): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB indisponível neste navegador.'));
      return;
    }
    const dbName =
      namespace === 'sorter'
        ? SORTER_DB_NAME
        : namespace === 'recebimento'
          ? RECEBIMENTO_DB_NAME
          : namespace === 'expedicao'
            ? EXPEDICAO_DB_NAME
            : PICKING_DB_NAME;
    const req = indexedDB.open(dbName, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Erro ao abrir banco local.'));
  });
}

function compactLegacySnapshot(snap: SavedSnapshot): { compacted: SavedSnapshot; changed: boolean } {
  if (snap.expedicaoData || snap.criteria?.positionMatchMode === 'expedicao') {
    return { compacted: snap, changed: false };
  }
  let changed = false;
  let rebuiltC1 = snap.c1HistoryIndex;
  const matchMode: 'transient' | 'recebimento' | 'empty_col_c' | 'all_positions' =
    snap.criteria?.positionMatchMode || 'transient';
  const sheets = snap.workbook.sheets.map((s, idx) => {
    if (idx !== snap.selectedSheetIndex && s.rows.length > 50) {
      changed = true;
      return { ...s, rows: [] };
    }
    if (!s.isCloudCompact && !s.isInventoryCompact && s.rows.length > 1500) {
      changed = true;
      const compactedSheet = compactSheetForInventory(
        s,
        snap.criteria?.dateColLetter || 'S',
        snap.criteria?.positionColLetter || 'C',
        matchMode
      );
      if (idx === snap.selectedSheetIndex && compactedSheet.c1HistoryIndex) {
        rebuiltC1 = compactedSheet.c1HistoryIndex;
      }
      return compactedSheet;
    }
    if (idx === snap.selectedSheetIndex && s.rows.length > 0 && (!rebuiltC1 || !s.c1HistoryIndex)) {
      const extracted = extractC1HistoryIndexFromSheet(s);
      if (extracted) {
        rebuiltC1 = extracted;
        if (!s.c1HistoryIndex) {
          changed = true;
          return { ...s, c1HistoryIndex: extracted };
        }
      }
    }
    return s;
  });

  if (rebuiltC1 && !snap.c1HistoryIndex) {
    changed = true;
  }

  if (!changed) return { compacted: snap, changed: false };
  return {
    compacted: {
      ...snap,
      ...(rebuiltC1 ? { c1HistoryIndex: rebuiltC1 } : {}),
      workbook: {
        ...snap.workbook,
        sheets,
      },
    },
    changed: true,
  };
}

export async function loadAllSnapshots(
  namespace: SnapshotNamespace = 'picking'
): Promise<SavedSnapshot[]> {
  try {
    const db = await openDb(namespace);
    const items: SavedSnapshot[] = [];
    const toUpdate: SavedSnapshot[] = [];

    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.openCursor();
      req.onsuccess = () => {
        const cursor = req.result;
        if (!cursor) {
          resolve();
          return;
        }
        try {
          const rawSnap = cursor.value as SavedSnapshot;
          const { compacted, changed } = compactLegacySnapshot(rawSnap);
          items.push(compacted);
          if (changed) toUpdate.push(compacted);
        } catch {
          cursor.continue();
          return;
        }
        cursor.continue();
      };
      req.onerror = () => reject(req.error);
    });

    // Persist compacted versions back to IndexedDB so future reloads stay tiny & instant
    if (toUpdate.length > 0) {
      for (const updated of toUpdate) {
        void saveSnapshot(updated, namespace);
      }
    }

    items.sort((a, b) => {
      const dateCmp = a.extractedDate.localeCompare(b.extractedDate);
      if (dateCmp !== 0) return dateCmp;
      return a.extractedAtIso.localeCompare(b.extractedAtIso);
    });
    return items;
  } catch {
    return [];
  }
}

export async function saveSnapshot(
  snapshot: SavedSnapshot,
  namespace: SnapshotNamespace = 'picking'
): Promise<void> {
  try {
    const db = await openDb(namespace);
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.put(snapshot);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function deleteSnapshotById(
  id: string,
  namespace: SnapshotNamespace = 'picking'
): Promise<void> {
  try {
    const db = await openDb(namespace);
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.delete(id);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function clearAllSnapshots(
  namespace: SnapshotNamespace = 'picking'
): Promise<void> {
  try {
    const db = await openDb(namespace);
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export function getTodayIsoDate(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function formatLocalDateIso(ms: number): string {
  const dt = new Date(ms);
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  const d = String(dt.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function getCaptureLocalDateIso(isoTimestamp?: string | null): string {
  if (isoTimestamp) {
    const trimmed = isoTimestamp.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;
    const ms = Date.parse(trimmed);
    if (Number.isFinite(ms)) return formatLocalDateIso(ms);
  }
  return getTodayIsoDate();
}

export function subtractDaysIso(isoDate: string, days = 1): string {
  const match = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return isoDate;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const dt = new Date(Date.UTC(year, month - 1, day - days));
  const y = dt.getUTCFullYear();
  const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function isValidCalendarParts(year: number, month: number, day: number): boolean {
  if (year < 2015 || year > 2099 || month < 1 || month > 12 || day < 1 || day > 31) {
    return false;
  }
  const dt = new Date(Date.UTC(year, month - 1, day));
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() === month - 1 &&
    dt.getUTCDate() === day
  );
}

/**
 * Returns the exclusive upper bound ISO date (YYYY-MM-DD) for the D-1 cutoff of a file.
 * When `reportDateIso` is provided (Data do Relatório), the cutoff is ALWAYS strictly before
 * `reportDateIso` (i.e. inclusive up to `reportDateIso - 1 dia`).
 * Example: report 01/12/2026 -> keeps records <= 30/11/2026 (< 2026-12-01);
 *          report 02/12/2026 -> keeps records <= 01/12/2026 (< 2026-12-02);
 *          report 05/12/2026 -> keeps records <= 04/12/2026 (< 2026-12-05).
 */
export function getOngoingDayCutoffIso(
  _capturedAtIso: string | null | undefined,
  calendarDateKeys: Iterable<string>,
  options?: { isBaseline?: boolean; reportDateIso?: string | null }
): string {
  if (options?.isBaseline) {
    // Never strip baseline (e.g. 13/11) records regardless of current calendar date
    return '9999-12-31';
  }

  if (options?.reportDateIso && /^\d{4}-\d{2}-\d{2}$/.test(options.reportDateIso)) {
    return options.reportDateIso;
  }

  let maxFileIso: string | null = null;
  for (const raw of calendarDateKeys) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(raw)) continue;
    if (maxFileIso === null || raw > maxFileIso) maxFileIso = raw;
  }

  if (!maxFileIso) {
    return getTodayIsoDate();
  }

  return maxFileIso;
}

export function formatIsoDatePtBr(isoDate: string): string {
  if (!isoDate) return '—';
  const match = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return isoDate;
  return `${match[3]}/${match[2]}/${match[1]}`;
}

export function isNovember13Text(text: string): boolean {
  if (!text) return false;
  return /(?:^|[^\d])13[.\-_/\s]?11(?:[^\d]|$)/.test(text);
}

export function detectIsoDateFromFilename(fileName: string): string | null {
  if (!fileName) return null;
  const base = fileName.replace(/\.[^.]+$/, '');

  // 1. ISO date format: YYYY-MM-DD / YYYY.MM.DD / YYYY_MM_DD
  const isoMatches = Array.from(
    base.matchAll(/(?:^|[^\d])(\d{4})[.\-_/\s](\d{1,2})[.\-_/\s](\d{1,2})(?=$|[^\d])/g)
  );
  for (let i = isoMatches.length - 1; i >= 0; i--) {
    const m = isoMatches[i];
    if (!m) continue;
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    if (isValidCalendarParts(year, month, day)) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  // 2. Brazilian date format: DD.MM, DD-MM, DD_MM, DD/MM (optional YY or YYYY), or DD MM
  const defaultYear = new Date().getFullYear();
  const brMatches = Array.from(
    base.matchAll(
      /(?:^|[^\d])(?:(\d{1,2})[.\-_/](\d{1,2})(?:[.\-_/](\d{2,4}))?|(\d{2})\s(\d{2})(?:\s(\d{2,4}))?)(?=$|[^\d])/g
    )
  );
  for (let i = brMatches.length - 1; i >= 0; i--) {
    const m = brMatches[i];
    if (!m) continue;
    // Skip version numbers like v1.2 or rev2.0
    const matchStart = m.index ?? 0;
    const leadingChar = m[0]?.[0] ?? '';
    if (/[vV]/.test(leadingChar) && !m[3] && !m[6]) {
      const prevChar = matchStart > 0 ? base[matchStart - 1] ?? '' : '';
      if (!prevChar || /[^a-zA-Z0-9]/.test(prevChar)) continue;
    }
    const day = Number(m[1] ?? m[4]);
    const month = Number(m[2] ?? m[5]);
    const rawYear = m[3] ?? m[6];
    let year = rawYear ? Number(rawYear) : defaultYear;
    if (year < 100) year += 2000;
    if (isValidCalendarParts(year, month, day)) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  // 3. Compact 8-digit Brazilian date: DDMMYYYY (e.g. 05122026)
  const compactMatches = Array.from(
    base.matchAll(/(?:^|[^\d])(\d{2})(\d{2})(20\d{2})(?=$|[^\d])/g)
  );
  for (let i = compactMatches.length - 1; i >= 0; i--) {
    const m = compactMatches[i];
    if (!m) continue;
    const day = Number(m[1]);
    const month = Number(m[2]);
    const year = Number(m[3]);
    if (isValidCalendarParts(year, month, day)) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }

  return null;
}

export function buildReportDateSnapshotId(
  prefix: string,
  reportDateIso: string,
  isBaseline = false
): string {
  const safePrefix = prefix.replace(/[^a-zA-Z0-9_-]/g, '_');
  const safeDate = /^\d{4}-\d{2}-\d{2}$/.test(reportDateIso)
    ? reportDateIso
    : getTodayIsoDate();
  return isBaseline ? `${safePrefix}_base_${safeDate}` : `${safePrefix}_${safeDate}`;
}

export function isBaseline1311Snapshot(snap: SavedSnapshot): boolean {
  if (snap.criteria?.positionMatchMode === 'all_positions') {
    return Boolean(snap.isBaseline);
  }
  return Boolean(
    snap.isBaseline ||
      isNovember13Text(snap.workbook.fileName) ||
      isNovember13Text(snap.label) ||
      snap.extractedDate.endsWith('-11-13')
  );
}

export function isPicking1311Baseline(snap: SavedSnapshot): boolean {
  return snap.criteria?.positionMatchMode !== 'all_positions' && isBaseline1311Snapshot(snap);
}

export function sortSnapshotsChronologically(list: SavedSnapshot[]): SavedSnapshot[] {
  const dateCache = new Map<string, string>();
  for (const s of list) {
    dateCache.set(s.id, getSnapshotReportDateKey(s));
  }
  return [...list].sort((a, b) => {
    const aBase = isPicking1311Baseline(a);
    const bBase = isPicking1311Baseline(b);
    if (aBase !== bBase) return aBase ? -1 : 1;
    const aDate = dateCache.get(a.id) || a.extractedDate;
    const bDate = dateCache.get(b.id) || b.extractedDate;
    const dateCmp = aDate.localeCompare(bDate);
    if (dateCmp !== 0) return dateCmp;
    return a.extractedAtIso.localeCompare(b.extractedAtIso);
  });
}

export function findBaselineSnapshot(snapshots: SavedSnapshot[]): SavedSnapshot | null {
  if (snapshots.length === 0) return null;
  const sorted = sortSnapshotsChronologically(snapshots);

  const explicit = sorted.find((s) => s.isBaseline);
  if (explicit) return explicit;

  if (sorted[0]?.criteria?.positionMatchMode === 'all_positions') {
    return sorted[0];
  }

  const nov13 = sorted.find(
    (s) =>
      isNovember13Text(s.workbook.fileName) ||
      isNovember13Text(s.label) ||
      s.extractedDate.endsWith('-11-13')
  );
  if (nov13) return nov13;

  return sorted[0] ?? null;
}

export function getBaselineCutoffDateKey(baselineSnap: SavedSnapshot | null): string {
  const todayIso = getTodayIsoDate();
  if (!baselineSnap) return `${todayIso.slice(0, 4)}-11-13`;
  const sheet =
    baselineSnap.workbook.sheets[baselineSnap.selectedSheetIndex] ||
    baselineSnap.workbook.sheets[0];

  if (baselineSnap.criteria?.positionMatchMode === 'all_positions') {
    return subtractDaysIso(getSnapshotReportDateKey(baselineSnap), 1);
  }

  if (sheet) {
    const rawExt = extractTransientData(sheet, baselineSnap.criteria);
    const nov13Day = rawExt.days.find((d) => d.isCalendarDate && d.key.endsWith('-11-13'));
    if (nov13Day) return nov13Day.key;
    const calendarDays = rawExt.days.filter((d) => d.isCalendarDate);
    const lastCalendarDay = calendarDays[calendarDays.length - 1];
    if (lastCalendarDay && isBaseline1311Snapshot(baselineSnap)) {
      return `${lastCalendarDay.key.slice(0, 4)}-11-13`;
    }
  }
  const year = (baselineSnap.extractedDate || todayIso).slice(0, 4);
  return `${year}-11-13`;
}

function getMaxAllowedCalendarIso(): string {
  const limit = new Date(Date.now() + 2 * 86400000);
  const y = limit.getFullYear();
  const m = String(limit.getMonth() + 1).padStart(2, '0');
  const d = String(limit.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function detectMaxCalendarDateFromSheet(
  sheet: ParsedSheetData | undefined,
  criteria: CriteriaConfig,
  excludeFromIso?: string
): string | null {
  if (!sheet) return null;
  if (
    !sheet.isCloudCompact &&
    sheet.detectedMaxCalendarDate !== undefined &&
    (!excludeFromIso ||
      !sheet.detectedMaxCalendarDate ||
      sheet.detectedMaxCalendarDate < excludeFromIso)
  ) {
    return sheet.detectedMaxCalendarDate;
  }
  if (sheet.rows.length === 0) {
    if (
      sheet.detectedMaxCalendarDate &&
      (!excludeFromIso || sheet.detectedMaxCalendarDate < excludeFromIso)
    ) {
      return sheet.detectedMaxCalendarDate;
    }
    return null;
  }

  const dateIdx = colLetterToIndex(criteria.dateColLetter);
  const startRow = criteria.hasHeaderRow ? 1 : 0;
  const maxAllowedIso = getMaxAllowedCalendarIso();

  let maxKey: string | null = null;
  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row) continue;
    const dateCell = row[dateIdx];
    if (!dateCell || (dateCell.raw === null && (dateCell.formatted ?? '').trim() === '')) continue;

    const parsed = parseFlexibleDate(dateCell);
    if (!parsed.isCalendarDate) continue;
    if (parsed.key < '2015-01-01' || parsed.key > maxAllowedIso) continue;
    if (excludeFromIso && parsed.key >= excludeFromIso) continue;

    if (!maxKey || parsed.key > maxKey) {
      maxKey = parsed.key;
    }
  }

  return maxKey;
}

/**
 * Extracts the canonical Data do Relatório (YYYY-MM-DD) for a snapshot:
 * 1. Date detected from the file name (e.g. 01.12 -> 2026-12-01, 02.12 -> 2026-12-02, 05.12 -> 2026-12-05).
 * 2. If the file name has no date, uses the maximum calendar date in Column S.
 * 3. Fallback to `snap.extractedDate` or today.
 */
export function getSnapshotReportDateKey(
  snap: SavedSnapshot,
  rawMaxCalendarDate?: string | null
): string {
  const fromName = detectIsoDateFromFilename(snap.workbook?.fileName || '');
  if (fromName) return fromName;

  const fromLabel = detectIsoDateFromFilename(snap.label || '');
  if (fromLabel) return fromLabel;

  // Keep demo/pinned 13/11 baseline anchored on 13/11 when filename has no date
  if (
    isPicking1311Baseline(snap) &&
    snap.extractedDate &&
    snap.extractedDate.endsWith('-11-13')
  ) {
    return snap.extractedDate;
  }

  // Prefer stored Data do Relatório over compacted/D-1 sheet dates to avoid double D-1 shifting
  if (snap.extractedDate && /^\d{4}-\d{2}-\d{2}$/.test(snap.extractedDate)) {
    return snap.extractedDate;
  }

  const sheet = snap.workbook.sheets[snap.selectedSheetIndex] || snap.workbook.sheets[0];
  const maxDateInSheet =
    rawMaxCalendarDate ?? detectMaxCalendarDateFromSheet(sheet, snap.criteria);
  if (maxDateInSheet) return maxDateInSheet;

  return getTodayIsoDate();
}

/**
 * Returns the inclusive D-1 cutoff date (Data do Relatório - 1 dia) for filtering and
 * daily history display.
 * - For PICKING's 13/11 baseline, returns 13/11 (anchors <= 13/11).
 * - For all other reports, returns exactly `subtractDaysIso(reportDate, 1)`
 *   (e.g. 01.12 -> 30/11/2026, 02.12 -> 01/12/2026, 05.12 -> 04/12/2026).
 */
export function getSnapshotCutoffDateKey(
  snap: SavedSnapshot,
  rawMaxCalendarDate?: string | null
): string {
  if (isPicking1311Baseline(snap)) {
    return getBaselineCutoffDateKey(snap);
  }
  const reportDate = getSnapshotReportDateKey(snap, rawMaxCalendarDate);
  return subtractDaysIso(reportDate, 1);
}

/**
 * Alias kept for daily history & reference date pickers: returns the D-1 cutoff date
 * displayed on each Histórico Diário row (e.g. 04/12/2026 for report 05.12.xlsx).
 */
export function getSnapshotFinalDateKey(
  snap: SavedSnapshot,
  rawMaxCalendarDate?: string | null
): string {
  return getSnapshotCutoffDateKey(snap, rawMaxCalendarDate);
}

/**
 * Deduplicates snapshots using the unique Data do Relatório (NOT the D-1 date) so
 * distinct daily reports (e.g. 01.12.xlsx and 02.12.xlsx) never overwrite each other.
 */
export function deduplicateSnapshotsByReportDate(list: SavedSnapshot[]): SavedSnapshot[] {
  if (list.length <= 1) return sortSnapshotsChronologically(list);

  const baselineCandidates: SavedSnapshot[] = [];
  const byReportDateKey = new Map<string, SavedSnapshot>();

  for (const snap of list) {
    if (isPicking1311Baseline(snap)) {
      baselineCandidates.push(snap);
      continue;
    }
    const reportKey = getSnapshotReportDateKey(snap);
    const existing = byReportDateKey.get(reportKey);
    if (!existing) {
      byReportDateKey.set(reportKey, snap);
    } else if (snap.extractedAtIso.localeCompare(existing.extractedAtIso) >= 0) {
      const inheritedC1 =
        snap.c1HistoryIndex ||
        snap.workbook?.sheets[snap.selectedSheetIndex]?.c1HistoryIndex ||
        existing.c1HistoryIndex ||
        existing.workbook?.sheets[existing.selectedSheetIndex]?.c1HistoryIndex;
      byReportDateKey.set(
        reportKey,
        inheritedC1 && !snap.c1HistoryIndex ? { ...snap, c1HistoryIndex: inheritedC1 } : snap
      );
    } else if (!existing.c1HistoryIndex) {
      const donorC1 =
        snap.c1HistoryIndex || snap.workbook?.sheets[snap.selectedSheetIndex]?.c1HistoryIndex;
      if (donorC1) {
        byReportDateKey.set(reportKey, { ...existing, c1HistoryIndex: donorC1 });
      }
    }
  }

  const chosenBaselineRaw =
    baselineCandidates.find((s) => s.isBaseline) ||
    baselineCandidates.sort((a, b) => b.extractedAtIso.localeCompare(a.extractedAtIso))[0] ||
    null;
  const baselineC1 =
    chosenBaselineRaw?.c1HistoryIndex ||
    baselineCandidates.find(
      (s) => s.c1HistoryIndex || s.workbook?.sheets[s.selectedSheetIndex]?.c1HistoryIndex
    )?.c1HistoryIndex ||
    baselineCandidates.find((s) => s.workbook?.sheets[s.selectedSheetIndex]?.c1HistoryIndex)
      ?.workbook?.sheets[0]?.c1HistoryIndex;
  const chosenBaseline =
    chosenBaselineRaw && baselineC1 && !chosenBaselineRaw.c1HistoryIndex
      ? { ...chosenBaselineRaw, c1HistoryIndex: baselineC1 }
      : chosenBaselineRaw;

  const uniquePost = Array.from(byReportDateKey.values());
  const combined = chosenBaseline ? [chosenBaseline, ...uniquePost] : uniquePost;
  return sortSnapshotsChronologically(combined);
}

export function deduplicateSnapshotsByFinalDate(list: SavedSnapshot[]): SavedSnapshot[] {
  return deduplicateSnapshotsByReportDate(list);
}

export function getSorterReportDateKey(snap: SorterSavedSnapshot): string {
  const fromName = detectIsoDateFromFilename(snap.workbook?.fileName || '');
  if (fromName) return fromName;
  const fromLabel = detectIsoDateFromFilename(snap.label || '');
  if (fromLabel) return fromLabel;
  if (snap.extractedDate && /^\d{4}-\d{2}-\d{2}$/.test(snap.extractedDate)) {
    return snap.extractedDate;
  }
  if (snap.maxFileTimestampMs && Number.isFinite(snap.maxFileTimestampMs)) {
    return formatLocalDateIso(snap.maxFileTimestampMs);
  }
  return getTodayIsoDate();
}

export function deduplicateSorterSnapshotsByReportDate(
  list: SorterSavedSnapshot[]
): SorterSavedSnapshot[] {
  const byReportDate = new Map<string, SorterSavedSnapshot>();
  for (const snap of list) {
    const key = getSorterReportDateKey(snap);
    const existing = byReportDate.get(key);
    if (!existing || snap.extractedAtIso.localeCompare(existing.extractedAtIso) >= 0) {
      byReportDate.set(key, snap);
    }
  }
  return Array.from(byReportDate.values()).sort((a, b) => {
    const ka = getSorterReportDateKey(a);
    const kb = getSorterReportDateKey(b);
    const d = ka.localeCompare(kb);
    if (d !== 0) return d;
    return a.extractedAtIso.localeCompare(b.extractedAtIso);
  });
}

export function getGeneralStockReportDateKey(record: GeneralStockFileRecord): string {
  const fromName = detectIsoDateFromFilename(record.workbook?.fileName || '');
  if (fromName) return fromName;
  const fromLabel = detectIsoDateFromFilename(record.label || '');
  if (fromLabel) return fromLabel;
  if (record.detectedDate && /^\d{4}-\d{2}-\d{2}$/.test(record.detectedDate)) {
    return record.detectedDate;
  }
  if (record.uploadedAtIso && /^\d{4}-\d{2}-\d{2}/.test(record.uploadedAtIso)) {
    return record.uploadedAtIso.slice(0, 10);
  }
  return getTodayIsoDate();
}

export function deduplicateGeneralStockFilesByReportDate(
  list: GeneralStockFileRecord[]
): GeneralStockFileRecord[] {
  const byReportDate = new Map<string, GeneralStockFileRecord>();
  const resolveC1 = (rec: GeneralStockFileRecord) => {
    if (rec.c1HistoryIndex) return rec.c1HistoryIndex;
    const sheet = rec.workbook?.sheets[rec.selectedSheetIndex ?? 0] || rec.workbook?.sheets[0];
    if (sheet?.c1HistoryIndex) return sheet.c1HistoryIndex;
    if (sheet && sheet.rows && sheet.rows.length > 1) {
      return extractC1HistoryIndexFromSheet(sheet);
    }
    return undefined;
  };

  for (const rec of list) {
    const key = getGeneralStockReportDateKey(rec);
    const existing = byReportDate.get(key);
    if (!existing) {
      byReportDate.set(key, rec);
    } else if ((rec.uploadedAtIso || '').localeCompare(existing.uploadedAtIso || '') >= 0) {
      const winnerSheet = rec.workbook?.sheets[rec.selectedSheetIndex ?? 0] || rec.workbook?.sheets[0];
      const winnerHasRows = Boolean(winnerSheet && winnerSheet.rows && winnerSheet.rows.length > 1);
      if (!winnerHasRows && !rec.c1HistoryIndex) {
        const donorC1 = resolveC1(existing);
        byReportDate.set(key, donorC1 ? { ...rec, c1HistoryIndex: donorC1 } : rec);
      } else {
        byReportDate.set(key, rec);
      }
    } else {
      const existingSheet =
        existing.workbook?.sheets[existing.selectedSheetIndex ?? 0] || existing.workbook?.sheets[0];
      const existingHasRows = Boolean(
        existingSheet && existingSheet.rows && existingSheet.rows.length > 1
      );
      if (!existingHasRows && !existing.c1HistoryIndex) {
        const donorC1 = resolveC1(rec);
        if (donorC1) {
          byReportDate.set(key, { ...existing, c1HistoryIndex: donorC1 });
        }
      }
    }
  }
  return sortGeneralStockFilesChronologically(Array.from(byReportDate.values()));
}

const SORTER_FGH_DB_NAME = 'transitolog_sorter_fgh_snapshots_db';

function openSorterFghDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB indisponível neste navegador.'));
      return;
    }
    const req = indexedDB.open(SORTER_FGH_DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Erro ao abrir banco local do Sorter.'));
  });
}

export async function loadAllSorterSnapshots(): Promise<SorterSavedSnapshot[]> {
  try {
    const db = await openSorterFghDb();
    const items: SorterSavedSnapshot[] = [];

    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.openCursor();
      req.onsuccess = () => {
        const cursor = req.result;
        if (!cursor) {
          resolve();
          return;
        }
        try {
          const item = cursor.value as SorterSavedSnapshot;
          if (item && item.id && item.criteria) {
            items.push(item);
          }
        } catch {
          cursor.continue();
          return;
        }
        cursor.continue();
      };
      req.onerror = () => reject(req.error);
    });

    items.sort((a, b) => {
      const dateCmp = a.extractedDate.localeCompare(b.extractedDate);
      if (dateCmp !== 0) return dateCmp;
      return a.extractedAtIso.localeCompare(b.extractedAtIso);
    });
    return items;
  } catch {
    return [];
  }
}

export async function saveSorterSnapshot(snapshot: SorterSavedSnapshot): Promise<void> {
  try {
    const db = await openSorterFghDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.put(snapshot);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function deleteSorterSnapshotById(id: string): Promise<void> {
  try {
    const db = await openSorterFghDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.delete(id);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function clearAllSorterSnapshots(): Promise<void> {
  try {
    const db = await openSorterFghDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

const GENERAL_STOCK_DB_NAME = 'transitolog_estoque_geral_db';

function openGeneralStockDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB indisponível neste navegador.'));
      return;
    }
    const req = indexedDB.open(GENERAL_STOCK_DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Erro ao abrir banco local do Estoque Geral.'));
  });
}

export function sortGeneralStockFilesChronologically(
  list: GeneralStockFileRecord[]
): GeneralStockFileRecord[] {
  return [...list].sort((a, b) => {
    const aIso = a.uploadedAtIso || '';
    const bIso = b.uploadedAtIso || '';
    const aDate = getGeneralStockReportDateKey(a);
    const bDate = getGeneralStockReportDateKey(b);
    const dateCmp = aDate.localeCompare(bDate);
    if (dateCmp !== 0) return dateCmp;
    return aIso.localeCompare(bIso);
  });
}

export async function loadAllGeneralStockFiles(): Promise<GeneralStockFileRecord[]> {
  try {
    const db = await openGeneralStockDb();
    const items: GeneralStockFileRecord[] = [];
    const toUpdate: GeneralStockFileRecord[] = [];

    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.openCursor();
      req.onsuccess = () => {
        const cursor = req.result;
        if (!cursor) {
          resolve();
          return;
        }
        try {
          const item = cursor.value as GeneralStockFileRecord;
          if (item && item.id && item.workbook) {
            const targetSheet =
              item.workbook.sheets[item.selectedSheetIndex ?? 0] || item.workbook.sheets[0];
            if (
              !item.c1HistoryIndex &&
              targetSheet &&
              ((targetSheet.rows && targetSheet.rows.length > 0) || targetSheet.c1HistoryIndex)
            ) {
              const extracted = extractC1HistoryIndexFromSheet(targetSheet);
              if (extracted) {
                const updated: GeneralStockFileRecord = {
                  ...item,
                  c1HistoryIndex: extracted,
                };
                items.push(updated);
                toUpdate.push(updated);
                cursor.continue();
                return;
              }
            }
            items.push(item);
          }
        } catch {
          cursor.continue();
          return;
        }
        cursor.continue();
      };
      req.onerror = () => reject(req.error);
    });

    if (toUpdate.length > 0) {
      for (const updated of toUpdate) {
        void saveGeneralStockFile(updated);
      }
    }

    return sortGeneralStockFilesChronologically(items);
  } catch {
    return [];
  }
}

export async function saveGeneralStockFile(record: GeneralStockFileRecord): Promise<void> {
  try {
    const db = await openGeneralStockDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.put(record);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function deleteGeneralStockFileById(id: string): Promise<void> {
  try {
    const db = await openGeneralStockDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.delete(id);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function clearAllGeneralStockFiles(): Promise<void> {
  try {
    const db = await openGeneralStockDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

const GENERAL_STOCK_MAPPING_DB_NAME = 'transitolog_estoque_geral_mapping_db';
const GENERAL_STOCK_MAPPING_KEY = 'active_mapping';
const GENERAL_STOCK_MAPPING_LOCAL_STORAGE_KEY = 'transitolog_de_para_cache_v1';

function sanitizeCachedMapping(mapping: GeneralStockMappingConfig): GeneralStockMappingConfig {
  if (!mapping || !Array.isArray(mapping.rules)) return mapping;
  const rules = mapping.rules.map((r) => {
    const norm = String(r.variation ?? '')
      .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/\s+/g, ' ')
      .trim()
      .toUpperCase();
    const compact = norm.replace(/[^A-Z0-9]/g, '');
    const isImported =
      norm === 'IMPORTED' ||
      compact === 'IMPORTED' ||
      norm === 'IMPORTADO' ||
      compact === 'IMPORTADO' ||
      /^IMPORTED(?:[\s\-_].*)?$/.test(norm);

    if (isImported) {
      return {
        ...r,
        category: 'Importado' as const,
        rawCategory: 'Importado',
      };
    }
    return r;
  });
  return {
    ...mapping,
    rules,
  };
}

function openGeneralStockMappingDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB indisponível neste navegador.'));
      return;
    }
    const req = indexedDB.open(GENERAL_STOCK_MAPPING_DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () =>
      reject(req.error || new Error('Erro ao abrir banco local do De/Para.'));
  });
}

export async function loadGeneralStockMapping(): Promise<GeneralStockMappingConfig | null> {
  let loaded: GeneralStockMappingConfig | null = null;
  try {
    const db = await openGeneralStockMappingDb();
    loaded = await new Promise<GeneralStockMappingConfig | null>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(GENERAL_STOCK_MAPPING_KEY);
      req.onsuccess = () => {
        const res = req.result as (GeneralStockMappingConfig & { id: string }) | undefined;
        resolve(res && Array.isArray(res.rules) ? res : null);
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    loaded = null;
  }

  // Fallback e sincronização a partir do localStorage
  if (!loaded && typeof window !== 'undefined' && window.localStorage) {
    try {
      const raw = localStorage.getItem(GENERAL_STOCK_MAPPING_LOCAL_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as GeneralStockMappingConfig;
        if (parsed && Array.isArray(parsed.rules)) {
          loaded = parsed;
        }
      }
    } catch {
      // ignore
    }
  }

  if (!loaded) return null;
  return sanitizeCachedMapping(loaded);
}

export async function saveGeneralStockMapping(
  mapping: GeneralStockMappingConfig
): Promise<void> {
  const sanitized = sanitizeCachedMapping(mapping);

  // 1. Salva no IndexedDB
  try {
    const db = await openGeneralStockMappingDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.put({ ...sanitized, id: GENERAL_STOCK_MAPPING_KEY });
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    // Continua para o localStorage
  }

  // 2. Salva no cache local do localStorage
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      localStorage.setItem(
        GENERAL_STOCK_MAPPING_LOCAL_STORAGE_KEY,
        JSON.stringify({ ...sanitized, id: GENERAL_STOCK_MAPPING_KEY })
      );
    } catch {
      // LocalStorage pode estourar cota em arquivos gigantescos, o IndexedDB já protege
    }
  }
}

export async function clearGeneralStockMapping(): Promise<void> {
  try {
    const db = await openGeneralStockMappingDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    // Continua para o localStorage
  }

  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      localStorage.removeItem(GENERAL_STOCK_MAPPING_LOCAL_STORAGE_KEY);
    } catch {
      // ignore
    }
  }
}

const C1_KARDEX_DB_NAME = 'transitolog_c1_kardex_db';

function openC1KardexDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB indisponível neste navegador.'));
      return;
    }
    const req = indexedDB.open(C1_KARDEX_DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Erro ao abrir banco local do Kardex C1-.'));
  });
}

function normalizeC1KardexRecord(record: C1KardexFileRecord): C1KardexFileRecord {
  const byPlt: Record<string, string> = {};
  const byIlpn: Record<string, { p: string; plt?: string }> = {};

  if (record.byPlt) {
    for (const [k, pos] of Object.entries(record.byPlt)) {
      const cleanPlt = k.trim().toUpperCase();
      const cleanPos = (pos || '').trim();
      if (cleanPlt && cleanPos && !byPlt[cleanPlt]) {
        byPlt[cleanPlt] = cleanPos;
      }
    }
  }
  if (record.byIlpn) {
    for (const [k, entry] of Object.entries(record.byIlpn)) {
      const cleanIlpn = k.trim().toUpperCase();
      const cleanPos = (entry?.p || '').trim();
      const cleanPlt = entry?.plt ? entry.plt.trim().toUpperCase() : undefined;
      if (cleanIlpn && cleanPos && !byIlpn[cleanIlpn]) {
        byIlpn[cleanIlpn] = cleanPlt ? { p: cleanPos, plt: cleanPlt } : { p: cleanPos };
      }
    }
  }

  return {
    ...record,
    byPlt,
    byIlpn,
  };
}

export async function loadAllC1KardexFiles(): Promise<C1KardexFileRecord[]> {
  try {
    const db = await openC1KardexDb();
    const items: C1KardexFileRecord[] = [];
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.openCursor();
      req.onsuccess = () => {
        const cursor = req.result;
        if (!cursor) {
          resolve();
          return;
        }
        try {
          const item = cursor.value as C1KardexFileRecord;
          if (item && item.id && item.reportDateIso) {
            items.push(normalizeC1KardexRecord(item));
          }
        } catch {
          cursor.continue();
          return;
        }
        cursor.continue();
      };
      req.onerror = () => reject(req.error);
    });
    return items.sort((a, b) => {
      const d = b.reportDateIso.localeCompare(a.reportDateIso);
      if (d !== 0) return d;
      return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
    });
  } catch {
    return [];
  }
}

export async function saveC1KardexFile(record: C1KardexFileRecord): Promise<void> {
  try {
    const normalized = normalizeC1KardexRecord(record);
    const db = await openC1KardexDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.put(normalized);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function deleteC1KardexFileById(id: string): Promise<void> {
  try {
    const db = await openC1KardexDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.delete(id);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}

export async function clearAllC1KardexFiles(): Promise<void> {
  try {
    const db = await openC1KardexDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    return;
  }
}



