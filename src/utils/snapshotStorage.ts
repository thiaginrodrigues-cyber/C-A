import type {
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
  let changed = false;
  const sheets = snap.workbook.sheets.map((s, idx) => {
    if (idx !== snap.selectedSheetIndex && s.rows.length > 50) {
      changed = true;
      return { ...s, rows: [] };
    }
    if (!s.isCloudCompact && !s.isInventoryCompact && s.rows.length > 1500) {
      changed = true;
      return compactSheetForInventory(
        s,
        snap.criteria?.dateColLetter || 'S',
        snap.criteria?.positionColLetter || 'C',
        snap.criteria?.positionMatchMode || 'transient'
      );
    }
    return s;
  });

  if (!changed) return { compacted: snap, changed: false };
  return {
    compacted: {
      ...snap,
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

/**
 * Returns the exclusive upper bound ISO date (YYYY-MM-DD) for the ongoing day of a file.
 * Always uses the latest calendar date present inside the file (`maxFileIso`) as the
 * exclusive cutoff, so only dates strictly BEFORE the file's last date are counted
 * (e.g. file ending on 01/12 counts up to 30/11; file ending on 02/12 counts up to 01/12).
 */
export function getOngoingDayCutoffIso(
  _capturedAtIso: string | null | undefined,
  calendarDateKeys: Iterable<string>,
  options?: { isBaseline?: boolean }
): string {
  const todayIso = getTodayIsoDate();
  if (options?.isBaseline) {
    return todayIso;
  }

  let maxFileIso: string | null = null;
  let minFileIso: string | null = null;
  for (const raw of calendarDateKeys) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(raw)) continue;
    if (maxFileIso === null || raw > maxFileIso) maxFileIso = raw;
    if (minFileIso === null || raw < minFileIso) minFileIso = raw;
  }

  if (!maxFileIso) {
    return todayIso;
  }

  // Whenever the file has at least two distinct calendar dates, ALWAYS exclude the file's
  // latest date so only completed days up to the day before the file's last date are counted.
  if (minFileIso !== null && minFileIso < maxFileIso) {
    return maxFileIso;
  }

  // Single-date file fallback: exclude if >= today, otherwise keep single historical day.
  return maxFileIso >= todayIso ? maxFileIso : todayIso;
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
  const matches = Array.from(
    base.matchAll(/(?:^|[^\d])(\d{2})[.\-_/\s](\d{2})(?:[.\-_/\s](\d{2,4}))?(?=$|[^\d])/g)
  );
  const match = matches[matches.length - 1];
  if (!match) return null;
  const day = Number(match[1]);
  const month = Number(match[2]);
  if (day < 1 || day > 31 || month < 1 || month > 12) return null;
  let year = match[3] ? Number(match[3]) : new Date().getFullYear();
  if (year < 100) year += 2000;
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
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

export function sortSnapshotsChronologically(list: SavedSnapshot[]): SavedSnapshot[] {
  const dateCache = new Map<string, string>();
  for (const s of list) {
    dateCache.set(s.id, getSnapshotFinalDateKey(s));
  }
  return [...list].sort((a, b) => {
    const aBase = isBaseline1311Snapshot(a);
    const bBase = isBaseline1311Snapshot(b);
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
    if (sheet) {
      const rawExt = extractTransientData(sheet, baselineSnap.criteria);
      const calendarDays = rawExt.days.filter((d) => d.isCalendarDate);
      const cutoffIso = getOngoingDayCutoffIso(
        baselineSnap.extractedAtIso,
        calendarDays.map((d) => d.key)
      );
      const completedDays = calendarDays.filter((d) => d.key < cutoffIso);
      const targetDays = completedDays.length > 0 ? completedDays : calendarDays;
      const lastCalendarDay = targetDays[targetDays.length - 1];
      if (lastCalendarDay) {
        return lastCalendarDay.key;
      }
    }
    return baselineSnap.extractedDate || todayIso;
  }

  if (sheet) {
    const rawExt = extractTransientData(sheet, baselineSnap.criteria);
    const nov13Day = rawExt.days.find((d) => d.isCalendarDate && d.key.endsWith('-11-13'));
    if (nov13Day) return nov13Day.key;
    const calendarDays = rawExt.days.filter((d) => d.isCalendarDate);
    const lastCalendarDay = calendarDays[calendarDays.length - 1];
    if (lastCalendarDay) {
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
    sheet.detectedMaxCalendarDate !== undefined &&
    (!excludeFromIso ||
      !sheet.detectedMaxCalendarDate ||
      sheet.detectedMaxCalendarDate < excludeFromIso)
  ) {
    return sheet.detectedMaxCalendarDate;
  }
  if (sheet.rows.length === 0) return null;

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

export function getSnapshotFinalDateKey(
  snap: SavedSnapshot,
  rawMaxCalendarDate?: string | null
): string {
  if (isBaseline1311Snapshot(snap)) {
    return getBaselineCutoffDateKey(snap);
  }
  const sheet = snap.workbook.sheets[snap.selectedSheetIndex] || snap.workbook.sheets[0];
  const fromName = detectIsoDateFromFilename(snap.workbook.fileName);
  const todayIso = getTodayIsoDate();

  // Always find the latest calendar date strictly BEFORE the file's own maximum date
  // (e.g., file ending on 01/12 -> 30/11; file ending on 02/12 -> 01/12).
  const maxDateInSheet =
    rawMaxCalendarDate ?? detectMaxCalendarDateFromSheet(sheet, snap.criteria);
  if (maxDateInSheet) {
    const prevDateInSheet = detectMaxCalendarDateFromSheet(
      sheet,
      snap.criteria,
      maxDateInSheet
    );
    if (prevDateInSheet) {
      return prevDateInSheet;
    }
  }

  return fromName || snap.extractedDate || maxDateInSheet || todayIso;
}

export function deduplicateSnapshotsByFinalDate(list: SavedSnapshot[]): SavedSnapshot[] {
  if (list.length <= 1) return list;

  // Pick the newest snapshot (by extractedAtIso) for each unique final date key,
  // preserving the 13/11 baseline as a single pinned origin.
  const baselineCandidates: SavedSnapshot[] = [];
  const byDateKey = new Map<string, SavedSnapshot>();

  for (const snap of list) {
    if (isBaseline1311Snapshot(snap)) {
      baselineCandidates.push(snap);
      continue;
    }
    const finalKey = getSnapshotFinalDateKey(snap);
    const existing = byDateKey.get(finalKey);
    if (!existing || snap.extractedAtIso.localeCompare(existing.extractedAtIso) >= 0) {
      byDateKey.set(finalKey, snap);
    }
  }

  const chosenBaseline =
    baselineCandidates.find((s) => s.isBaseline) ||
    baselineCandidates.sort((a, b) => b.extractedAtIso.localeCompare(a.extractedAtIso))[0] ||
    null;

  const uniquePost = Array.from(byDateKey.values());
  const combined = chosenBaseline ? [chosenBaseline, ...uniquePost] : uniquePost;
  return sortSnapshotsChronologically(combined);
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
    const aDate =
      a.detectedDate ||
      detectIsoDateFromFilename(a.workbook?.fileName || '') ||
      aIso.slice(0, 10);
    const bDate =
      b.detectedDate ||
      detectIsoDateFromFilename(b.workbook?.fileName || '') ||
      bIso.slice(0, 10);
    const dateCmp = aDate.localeCompare(bDate);
    if (dateCmp !== 0) return dateCmp;
    return aIso.localeCompare(bIso);
  });
}

export async function loadAllGeneralStockFiles(): Promise<GeneralStockFileRecord[]> {
  try {
    const db = await openGeneralStockDb();
    const items: GeneralStockFileRecord[] = [];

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



