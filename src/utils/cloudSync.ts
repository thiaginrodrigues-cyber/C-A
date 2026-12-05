import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocFromCache,
  getDocFromServer,
  getDocs,
  getDocsFromCache,
  getDocsFromServer,
  onSnapshot,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  type DocumentReference,
  type DocumentSnapshot,
  type Query,
  type QuerySnapshot,
  type Unsubscribe,
} from 'firebase/firestore';
import {
  db,
  handleFirestoreError,
  isFirestoreQuotaExceeded,
  isQuotaExceededError,
  markFirestoreQuotaExceeded,
  OperationType,
} from '../firebase';
import type {
  CriteriaConfig,
  GeneralStockCloudBucket,
  GeneralStockCloudSampleRow,
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
  GeneralStockMappingRule,
  HistoricoTotaisDoc,
  HistoricoTotaisFaseSetorItem,
  HistoricoTotaisPrazo,
  ParsedCell,
  ParsedSheetData,
  SavedSnapshot,
  SorterCloudBucket,
  SorterCloudSampleRow,
  SorterCriteriaConfig,
  SorterSavedSnapshot,
  TransientFamily,
} from '../types/warehouse';
import { colLetterToIndex, extractTransientData } from './excelParser';
import {
  buildGeneralStockCloudPayloadData,
  extractGeneralStockReportAnalytics,
  getEffectiveAnalyticsIsoDate,
  getReportDefaultIsoDate,
  normalizeCategoryName,
  normalizeCompactKey,
  normalizePlainText,
} from './generalStockEngine';
import { buildSorterCloudPayloadData, extractSorterAnalytics } from './sorterEngine';
import { extractTransientDataForSnapshot } from './inventoryComparison';
import { classifyCalendarDateTier } from './timeAlertTiers';
import {
  deduplicateSnapshotsByReportDate,
  detectIsoDateFromFilename,
  formatIsoDatePtBr,
  getSnapshotCutoffDateKey,
  getSnapshotReportDateKey,
  getSorterReportDateKey,
  getTodayIsoDate,
  isBaseline1311Snapshot,
  sortGeneralStockFilesChronologically,
  sortSnapshotsChronologically,
} from './snapshotStorage';


export const DEFAULT_PANEL_ID = 'principal';

export interface CloudCompactRecord {
  d: string; // dateKey
  l: string; // dateLabel
  s: number; // dateSortValue
  c: boolean; // isCalendarDate
  p: string; // normalizedCode
  f: TransientFamily;
  q: number; // quantity
  n: number; // rowCount
}

export interface CloudSampleRow {
  r: number; // rowNumber
  p: string; // rawPosition
  n: string; // normalizedCode
  d: string; // dateLabel
  q: number; // quantity
  c0: string;
  c1: string;
  c2: string;
}

export interface CloudSnapshotDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  label: string;
  fileName: string;
  fileSize: number;
  extension: string;
  sheetName: string;
  hasDetectedHeader: boolean;
  extractedDate: string;
  extractedAtIso: string;
  isBaseline: boolean;
  positionColLetter: string;
  quantityColLetter: string;
  dateColLetter: string;
  records: CloudCompactRecord[];
  sampleRows: CloudSampleRow[];
}

export interface CloudPanelLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  baselineSnapshotId: string;
  latestSnapshotId: string;
  snapshots: SavedSnapshot[];
}

export function sanitizeFirestoreId(id: string): string {
  const cleaned = id.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 128);
  return cleaned || `id_${Date.now()}`;
}

export function getSorterCloudPanelId(panelId: string = DEFAULT_PANEL_ID): string {
  return sanitizeFirestoreId(`${panelId}_sorter`).slice(0, 64);
}

export function getSectorCloudPanelId(
  panelId: string = DEFAULT_PANEL_ID,
  sector: 'recebimento' | 'expedicao'
): string {
  return sanitizeFirestoreId(`${panelId}_${sector}`).slice(0, 64);
}

export function getPanelIdFromUrl(): string {
  if (typeof window === 'undefined') return DEFAULT_PANEL_ID;
  const params = new URLSearchParams(window.location.search);
  const raw = params.get('painel')?.trim();
  if (raw && /^[a-zA-Z0-9_-]{1,64}$/.test(raw)) {
    return raw;
  }
  return DEFAULT_PANEL_ID;
}

export function isReadOnlyQueryParam(): boolean {
  if (typeof window === 'undefined') return false;
  const params = new URLSearchParams(window.location.search);
  const modo = params.get('modo')?.trim().toLowerCase();
  const view = params.get('view')?.trim().toLowerCase();
  return modo === 'leitura' || view === '1' || view === 'true';
}

export function buildShareUrl(
  panelId: string = DEFAULT_PANEL_ID,
  readOnly = true
): string {
  if (typeof window === 'undefined') return '';
  const url = new URL(window.location.href);
  if (url.hostname.startsWith('ais-dev-')) {
    url.hostname = url.hostname.replace(/^ais-dev-/, 'ais-pre-');
  }
  url.search = '';
  if (panelId && panelId !== DEFAULT_PANEL_ID) {
    url.searchParams.set('painel', panelId);
  }
  if (readOnly) {
    url.searchParams.set('modo', 'leitura');
  }
  url.hash = '';
  return url.toString();
}

function nonEmptyTrimmed(value: string | undefined | null, fallback: string, maxLen: number): string {
  const cleaned = String(value ?? '').trim();
  return (cleaned || fallback).slice(0, maxLen);
}

export function compactSnapshotForCloud(
  snapshot: SavedSnapshot,
  panelId: string,
  ownerUid: string
): Omit<CloudSnapshotDoc, 'createdAt' | 'updatedAt'> {
  const sheet =
    snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
    snapshot.workbook.sheets[0];

  const ext = sheet
    ? extractTransientData(sheet, snapshot.criteria)
    : {
        records: [],
        days: [],
        totalRowsEvaluated: 0,
        ignoredPositions: [],
        ignoredRowCount: 0,
        emptyPositionRowCount: 0,
      };

  const canonicalDateKey = nonEmptyTrimmed(
    getSnapshotReportDateKey(snapshot) || snapshot.extractedDate,
    getTodayIsoDate(),
    20
  );
  const isBase = isBaseline1311Snapshot(snapshot);

  // Aggregate by (dateKey, normalizedCode) so any huge workbook compresses into a clean compact array (<100KB)
  const bucketMap = new Map<string, CloudCompactRecord>();
  for (const rec of ext.records) {
    const qty = Number.isFinite(rec.quantity) ? rec.quantity : 0;
    const key = `${rec.dateKey}__${rec.normalizedCode}`;
    const existing = bucketMap.get(key);
    if (existing) {
      existing.q += qty;
      existing.n += 1;
    } else {
      bucketMap.set(key, {
        d: nonEmptyTrimmed(rec.dateKey, 'SEM_DATA', 32),
        l: nonEmptyTrimmed(rec.dateLabel, rec.dateKey || 'Sem data', 32),
        s: Number.isFinite(rec.dateSortValue) ? rec.dateSortValue : 0,
        c: Boolean(rec.isCalendarDate),
        p: nonEmptyTrimmed(rec.normalizedCode, rec.family, 48),
        f: rec.family,
        q: qty,
        n: 1,
      });
    }
  }

  let records = Array.from(bucketMap.values());
  if (records.length > 5000) {
    // Keep newest dates if ever above Firestore list rule limit of 5000
    records = records
      .sort((a, b) => b.s - a.s)
      .slice(0, 5000)
      .sort((a, b) => a.s - b.s);
  }

  // Sample representative rows for the audit drawer (max 500 items)
  const sampleRows: CloudSampleRow[] = [];
  if (ext.records.length > 0) {
    const step = Math.max(1, Math.floor(ext.records.length / 450));
    for (let i = 0; i < ext.records.length && sampleRows.length < 500; i += step) {
      const rec = ext.records[i];
      if (!rec) continue;
      sampleRows.push({
        r: Number.isFinite(rec.rowNumber) ? rec.rowNumber : i + 1,
        p: nonEmptyTrimmed(rec.rawPosition, rec.normalizedCode, 60),
        n: nonEmptyTrimmed(rec.normalizedCode, rec.family, 48),
        d: nonEmptyTrimmed(rec.dateLabel, rec.dateKey || 'Sem data', 32),
        q: Number.isFinite(rec.quantity) ? rec.quantity : 0,
        c0: String(rec.rawRow[0]?.formatted || '').slice(0, 60),
        c1: String(rec.rawRow[1]?.formatted || '').slice(0, 60),
        c2: String(rec.rawRow[2]?.formatted || rec.rawPosition || '').slice(0, 60),
      });
    }
  }

  const rawFileSize = Number(snapshot.workbook.fileSize);
  const payload: Omit<CloudSnapshotDoc, 'createdAt' | 'updatedAt'> = {
    id: sanitizeFirestoreId(snapshot.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    label: nonEmptyTrimmed(snapshot.label || snapshot.workbook.fileName, 'Planilha', 200),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'planilha.xlsx', 200),
    fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
    extension: nonEmptyTrimmed(snapshot.workbook.extension, 'xlsx', 20),
    sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
    hasDetectedHeader: Boolean(sheet?.hasDetectedHeader ?? true),
    extractedDate: canonicalDateKey,
    extractedAtIso: nonEmptyTrimmed(snapshot.extractedAtIso, new Date().toISOString(), 50),
    isBaseline: isBase,
    positionColLetter: nonEmptyTrimmed(snapshot.criteria.positionColLetter, 'C', 10),
    quantityColLetter: nonEmptyTrimmed(snapshot.criteria.quantityColLetter, 'L', 10),
    dateColLetter: nonEmptyTrimmed(snapshot.criteria.dateColLetter, 'S', 10),
    records,
    sampleRows,
  };

  // Safety guard against Firestore's 1 MiB document size limit
  try {
    let approxBytes = JSON.stringify(payload).length;
    if (approxBytes > 850_000 && payload.sampleRows.length > 50) {
      payload.sampleRows = payload.sampleRows.slice(0, 50);
      approxBytes = JSON.stringify(payload).length;
    }
    if (approxBytes > 880_000) {
      payload.sampleRows = [];
    }
  } catch {
    payload.sampleRows = [];
  }

  return payload;
}

function emptyCell(): ParsedCell {
  return { raw: null, formatted: '', type: 'z' };
}

function textCell(val: string): ParsedCell {
  return { raw: val, formatted: val, type: 's' };
}

function numCell(val: number): ParsedCell {
  return { raw: val, formatted: String(val), type: 'n' };
}

export function rehydrateCloudSnapshot(data: CloudSnapshotDoc): SavedSnapshot {
  const posIdx = colLetterToIndex(data.positionColLetter || 'C');
  const qtyIdx = colLetterToIndex(data.quantityColLetter || 'L');
  const dateIdx = colLetterToIndex(data.dateColLetter || 'S');
  const colCount = Math.max(posIdx + 1, qtyIdx + 1, dateIdx + 1, 19);

  // Build sample lookup for enriching audit rows
  const sampleLookup = new Map<string, CloudSampleRow>();
  for (const sr of data.sampleRows || []) {
    const key = `${sr.n}__${sr.d}`;
    if (!sampleLookup.has(key)) sampleLookup.set(key, sr);
  }

  const headerRow: ParsedCell[] = Array.from({ length: colCount }, () => emptyCell());
  headerRow[0] = textCell('ID_PALETE');
  headerRow[1] = textCell('DEPOSITO');
  headerRow[posIdx] = textCell('POSICAO');
  headerRow[qtyIdx] = textCell('QUANTIDADE');
  headerRow[dateIdx] = textCell('DATA_SALDO');

  const rows: ParsedCell[][] = [headerRow];

  const isSectorAllPositions =
    data.panelId.endsWith('_recebimento') || data.panelId.endsWith('_expedicao');

  const isSorterMode =
    !isSectorAllPositions &&
    (data.panelId.endsWith('_sorter') ||
      (data.records || []).some((r) => r.f === 'SORTER' || r.p === 'COLUNA C VAZIA'));

  for (const rec of data.records || []) {
    if (Number.isFinite(rec.q) && rec.q < 0) continue;
    const row: ParsedCell[] = Array.from({ length: colCount }, () => emptyCell());
    const sample = sampleLookup.get(`${rec.p}__${rec.l}`);
    if (sample?.c0) row[0] = textCell(sample.c0);
    if (sample?.c1) row[1] = textCell(sample.c1);
    row[posIdx] = isSorterMode ? emptyCell() : textCell(rec.p);
    row[qtyIdx] = numCell(Number.isFinite(rec.q) ? rec.q : 0);
    if (rec.d !== 'SEM_DATA') {
      const normalizedDateText =
        rec.c && /^\d{4}-\d{2}-\d{2}$/.test(rec.d) ? formatIsoDatePtBr(rec.d) : rec.l;
      if (normalizedDateText) {
        row[dateIdx] = textCell(normalizedDateText);
      }
    }
    rows.push(row);
  }

  let trueMaxCalendarDate: string | null = null;
  for (const rec of data.records || []) {
    if (rec.c && /^\d{4}-\d{2}-\d{2}$/.test(rec.d)) {
      if (trueMaxCalendarDate === null || rec.d > trueMaxCalendarDate) {
        trueMaxCalendarDate = rec.d;
      }
    }
  }
  const resolvedReportDate =
    detectIsoDateFromFilename(data.fileName) ||
    trueMaxCalendarDate ||
    data.extractedDate ||
    getTodayIsoDate();

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: rows.length,
    colCount,
    rows,
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: trueMaxCalendarDate || data.extractedDate || null,
  };

  const criteria: CriteriaConfig = {
    positionColLetter: data.positionColLetter || 'C',
    quantityColLetter: data.quantityColLetter || 'L',
    dateColLetter: data.dateColLetter || 'S',
    hasHeaderRow: true,
    positionMatchMode: isSectorAllPositions
      ? 'all_positions'
      : isSorterMode
        ? 'empty_col_c'
        : 'transient',
    enabledFamilies: {
      PICSHORT: true,
      SUBIDA: true,
      RUA: true,
    },
    excludeZeroQty: false,
    minQty: '',
    maxQty: '',
    textFilter: '',
    alerts: {
      PICSHORT: null,
      SUBIDA: null,
      RUA: null,
    },
  };

  return {
    id: data.id,
    label: data.label,
    extractedDate: resolvedReportDate,
    extractedAtIso: data.extractedAtIso,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.extractedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    criteria,
    isBaseline: data.isBaseline || undefined,
  };
}

async function readDocSmart(
  ref: DocumentReference,
  path: string,
  forceServer = false
): Promise<DocumentSnapshot> {
  if (isFirestoreQuotaExceeded()) {
    try {
      return await getDocFromCache(ref);
    } catch (cacheErr) {
      handleFirestoreError(
        new Error('Quota limit exceeded (resource-exhausted)'),
        OperationType.GET,
        path
      );
      throw cacheErr;
    }
  }
  try {
    return forceServer ? await getDocFromServer(ref) : await getDoc(ref);
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
    }
    try {
      return await getDocFromCache(ref);
    } catch {
      handleFirestoreError(err, OperationType.GET, path);
    }
  }
}

async function readDocsSmart(
  q: Query,
  path: string,
  forceServer = false
): Promise<QuerySnapshot> {
  if (isFirestoreQuotaExceeded()) {
    try {
      return await getDocsFromCache(q);
    } catch (cacheErr) {
      handleFirestoreError(
        new Error('Quota limit exceeded (resource-exhausted)'),
        OperationType.LIST,
        path
      );
      throw cacheErr;
    }
  }
  try {
    return forceServer ? await getDocsFromServer(q) : await getDocs(q);
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
    }
    try {
      return await getDocsFromCache(q);
    } catch {
      handleFirestoreError(err, OperationType.LIST, path);
    }
  }
}

const PANEL_DOC_CACHE_TTL_MS = 15_000;
const panelDocCache = new Map<string, { fetchedAt: number; snap: DocumentSnapshot }>();

function invalidatePanelDocCache(safePanelId: string): void {
  panelDocCache.delete(safePanelId);
}

async function readPanelDocSmart(
  safePanelId: string,
  forceServer = false
): Promise<DocumentSnapshot> {
  if (!forceServer) {
    const cached = panelDocCache.get(safePanelId);
    if (cached && Date.now() - cached.fetchedAt < PANEL_DOC_CACHE_TTL_MS) {
      return cached.snap;
    }
  }
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);
  const snap = await readDocSmart(panelRef, panelPath, forceServer);
  panelDocCache.set(safePanelId, { fetchedAt: Date.now(), snap });
  return snap;
}

export function isInvalidLegacyGeneralDemoReport(report: GeneralStockFileRecord): boolean {
  const idLower = (report.id || '').toLowerCase();
  const fileLower = (report.workbook?.fileName || '').toLowerCase();
  const bucketsCount = report.cloudBuckets?.length ?? 0;
  const colL = (report.cloudHeaders?.colL || '').toUpperCase();
  if (idLower.startsWith('geral-demo-') && fileLower === 'exemplo_posicoes_transitorias.xlsx') {
    return true;
  }
  if (
    report.isCloudCompact &&
    fileLower === 'exemplo_posicoes_transitorias.xlsx' &&
    bucketsCount === 0 &&
    colL === 'QUANTIDADE'
  ) {
    return true;
  }
  return false;
}

export async function loadCloudPanelSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudPanelLoadResult> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);

  const panelSnap = await readPanelDocSmart(safePanelId, forceServer);

  if (!panelSnap.exists()) {
    return {
      exists: false,
      isPublished: false,
      ownerUid: null,
      baselineSnapshotId: '',
      latestSnapshotId: '',
      snapshots: [],
    };
  }

  const panelData = panelSnap.data() as {
    isPublished?: boolean;
    ownerUid?: string;
    baselineSnapshotId?: string;
    latestSnapshotId?: string;
  };

  const snapshotsPath = `panels/${safePanelId}/snapshots`;
  const snapsQuery = query(
    collection(db, 'panels', safePanelId, 'snapshots'),
    where('isPublished', '==', true)
  );
  const snapList = await readDocsSmart(snapsQuery, snapshotsPath, forceServer);

  const rehydrated: SavedSnapshot[] = [];
  snapList.forEach((docSnap) => {
    const raw = docSnap.data() as CloudSnapshotDoc;
    rehydrated.push(rehydrateCloudSnapshot(raw));
  });

  return {
    exists: true,
    isPublished: Boolean(panelData.isPublished),
    ownerUid: panelData.ownerUid || null,
    baselineSnapshotId: panelData.baselineSnapshotId || '',
    latestSnapshotId: panelData.latestSnapshotId || '',
    snapshots: sortSnapshotsChronologically(rehydrated),
  };
}

export function subscribeCloudPanelSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  onUpdate: (result: CloudPanelLoadResult) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const panelPath = `panels/${safePanelId}`;
  const snapshotsPath = `panels/${safePanelId}/snapshots`;
  const panelRef = doc(db, 'panels', safePanelId);
  const snapshotsQuery = query(
    collection(db, 'panels', safePanelId, 'snapshots'),
    where('isPublished', '==', true)
  );

  let latestPanelExists = false;
  let latestPanelData: {
    isPublished?: boolean;
    ownerUid?: string;
    baselineSnapshotId?: string;
    latestSnapshotId?: string;
  } = {};
  let latestSnapshots: SavedSnapshot[] = [];
  let panelReady = false;
  let snapsReady = false;
  let emitTimer: ReturnType<typeof setTimeout> | null = null;

  const scheduleEmit = () => {
    if (!panelReady || !snapsReady) return;
    if (emitTimer) clearTimeout(emitTimer);
    emitTimer = setTimeout(() => {
      emitTimer = null;
      if (!latestPanelExists) {
        onUpdate({
          exists: false,
          isPublished: false,
          ownerUid: null,
          baselineSnapshotId: '',
          latestSnapshotId: '',
          snapshots: [],
        });
        return;
      }
      onUpdate({
        exists: true,
        isPublished: Boolean(latestPanelData.isPublished),
        ownerUid: latestPanelData.ownerUid || null,
        baselineSnapshotId: latestPanelData.baselineSnapshotId || '',
        latestSnapshotId: latestPanelData.latestSnapshotId || '',
        snapshots: deduplicateSnapshotsByReportDate(latestSnapshots),
      });
    }, 120);
  };

  const unsubPanel = onSnapshot(
    panelRef,
    (snap) => {
      panelReady = true;
      latestPanelExists = snap.exists();
      latestPanelData = snap.exists()
        ? (snap.data() as typeof latestPanelData)
        : {};
      scheduleEmit();
    },
    (err) => {
      try {
        handleFirestoreError(err, OperationType.GET, panelPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  const unsubSnaps = onSnapshot(
    snapshotsQuery,
    (snapList) => {
      snapsReady = true;
      const rehydrated: SavedSnapshot[] = [];
      snapList.forEach((docSnap) => {
        const raw = docSnap.data() as CloudSnapshotDoc;
        rehydrated.push(rehydrateCloudSnapshot(raw));
      });
      latestSnapshots = sortSnapshotsChronologically(rehydrated);
      scheduleEmit();
    },
    (err) => {
      try {
        handleFirestoreError(err, OperationType.LIST, snapshotsPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  return () => {
    if (emitTimer) clearTimeout(emitTimer);
    unsubPanel();
    unsubSnaps();
  };
}

export interface PublishSnapshotsResult {
  publishedDatesMap: Map<string, string>;
  publishedHashesMap: Map<string, string>;
  orderedDateLabels: string[];
}

export async function publishSnapshotsToCloud(
  panelId: string,
  snapshots: SavedSnapshot[],
  ownerUid: string,
  baselineSnapshotId: string,
  latestSnapshotId: string,
  previousHashes?: Map<string, string>
): Promise<PublishSnapshotsResult> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  invalidatePanelDocCache(safePanelId);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid);
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);

  if (isFirestoreQuotaExceeded()) {
    handleFirestoreError(
      new Error('Quota limit exceeded (resource-exhausted)'),
      OperationType.WRITE,
      panelPath
    );
  }

  const orderedSnapshots = deduplicateSnapshotsByReportDate(snapshots);

  const panelSnap = await readDocSmart(panelRef, panelPath, false);

  const effectiveBaselineId = sanitizeFirestoreId(
    baselineSnapshotId || orderedSnapshots[0]?.id || ''
  );
  const effectiveLatestId = sanitizeFirestoreId(
    latestSnapshotId || orderedSnapshots[orderedSnapshots.length - 1]?.id || ''
  );

  const panelMeta = {
    isPublished: true,
    baselineSnapshotId: effectiveBaselineId,
    latestSnapshotId: effectiveLatestId,
    snapshotCount: orderedSnapshots.length,
    updatedAt: serverTimestamp(),
  };

  if (!panelSnap.exists()) {
    try {
      await setDoc(panelRef, {
        id: safePanelId,
        ownerUid: safeOwnerUid,
        ...panelMeta,
        createdAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, panelPath);
    }
  } else {
    try {
      await updateDoc(panelRef, panelMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, panelPath);
    }
  }

  const snapshotsPath = `panels/${safePanelId}/snapshots`;
  let existingDocs;
  try {
    existingDocs = await getDocs(collection(db, 'panels', safePanelId, 'snapshots'));
  } catch {
    try {
      existingDocs = await getDocs(
        query(collection(db, 'panels', safePanelId, 'snapshots'), where('isPublished', '==', true))
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, snapshotsPath);
    }
  }

  const existingIds = new Set<string>();
  existingDocs.forEach((d) => existingIds.add(d.id));

  const targetIds = new Set<string>();
  const publishedDatesMap = new Map<string, string>();
  const publishedHashesMap = new Map<string, string>();
  const orderedDateLabels: string[] = [];

  for (const snap of orderedSnapshots) {
    const snapId = sanitizeFirestoreId(snap.id);
    const snapHash = computePickingSnapshotHash(snap);
    const extractedDate = nonEmptyTrimmed(
      getSnapshotReportDateKey(snap) || snap.extractedDate,
      getTodayIsoDate(),
      20
    );
    const cutoffDate = getSnapshotCutoffDateKey(snap);
    targetIds.add(snapId);
    publishedDatesMap.set(snapId, extractedDate);
    publishedHashesMap.set(snapId, snapHash);
    orderedDateLabels.push(formatIsoDatePtBr(cutoffDate).slice(0, 5) || snap.label);

    if (existingIds.has(snapId) && previousHashes?.get(snapId) === snapHash) {
      continue;
    }

    const snapRef = doc(db, 'panels', safePanelId, 'snapshots', snapId);
    const snapPath = `panels/${safePanelId}/snapshots/${snapId}`;
    const payload = compactSnapshotForCloud(snap, safePanelId, safeOwnerUid);

    if (existingIds.has(snapId)) {
      try {
        await updateDoc(snapRef, {
          ...payload,
          updatedAt: serverTimestamp(),
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.UPDATE, snapPath);
      }
    } else {
      try {
        await setDoc(snapRef, {
          ...payload,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.CREATE, snapPath);
      }
    }
  }

  // Delete cloud snapshots removed or superseded locally (e.g. stale dates)
  for (const oldId of existingIds) {
    if (!targetIds.has(oldId)) {
      const oldPath = `panels/${safePanelId}/snapshots/${oldId}`;
      try {
        await deleteDoc(doc(db, 'panels', safePanelId, 'snapshots', oldId));
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, oldPath);
      }
    }
  }

  return { publishedDatesMap, publishedHashesMap, orderedDateLabels };
}

export async function saveCompactSnapshotToCloud(
  snapshot: SavedSnapshot,
  panelId: string = DEFAULT_PANEL_ID,
  ownerUid: string = ''
): Promise<boolean> {
  if (isFirestoreQuotaExceeded()) return false;
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const snapId = sanitizeFirestoreId(snapshot.id);
  const snapPath = `panels/${safePanelId}/snapshots/${snapId}`;
  try {
    const payload = compactSnapshotForCloud(snapshot, safePanelId, ownerUid);
    const snapRef = doc(db, 'panels', safePanelId, 'snapshots', snapId);
    await setDoc(
      snapRef,
      {
        ...payload,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      },
      { merge: true }
    );
    return true;
  } catch (error) {
    if (isQuotaExceededError(error)) {
      markFirestoreQuotaExceeded();
      return false;
    }
    handleFirestoreError(error, OperationType.WRITE, snapPath);
    return false;
  }
}

export async function clearCloudPanelSnapshots(panelId: string): Promise<void> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);

  let panelSnap;
  try {
    panelSnap = await getDocFromServer(panelRef);
  } catch {
    try {
      panelSnap = await getDoc(panelRef);
    } catch (error) {
      handleFirestoreError(error, OperationType.GET, panelPath);
    }
  }
  if (!panelSnap.exists()) return;

  const snapshotsPath = `panels/${safePanelId}/snapshots`;
  let existingDocs;
  try {
    existingDocs = await getDocsFromServer(collection(db, 'panels', safePanelId, 'snapshots'));
  } catch {
    try {
      existingDocs = await getDocs(
        query(collection(db, 'panels', safePanelId, 'snapshots'), where('isPublished', '==', true))
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, snapshotsPath);
    }
  }

  for (const d of existingDocs.docs) {
    try {
      await deleteDoc(d.ref);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `${snapshotsPath}/${d.id}`);
    }
  }

  try {
    await updateDoc(panelRef, {
      baselineSnapshotId: '',
      latestSnapshotId: '',
      snapshotCount: 0,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, panelPath);
  }
}

// ---------------------------------------------------------------------------
// SORTER (Columns F, G, H + 48h / >7d Aging Alerts) Cloud Sync
// ---------------------------------------------------------------------------

export interface CloudSorterSnapshotDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  label: string;
  fileName: string;
  fileSize: number;
  extension: string;
  sheetName: string;
  hasDetectedHeader: boolean;
  extractedDate: string;
  extractedAtIso: string;
  colFLetter: string;
  colGLetter: string;
  colHLetter: string;
  dateColLetter: string;
  colFHeader: string;
  colGHeader: string;
  colHHeader: string;
  dateHeader: string;
  referenceMode: string;
  maxFileDateIso: string;
  buckets: SorterCloudBucket[];
  sampleRows: SorterCloudSampleRow[];
}

export interface CloudSorterLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  snapshots: SorterSavedSnapshot[];
}

export function computePickingSnapshotHash(s: SavedSnapshot): string {
  const sheetName =
    s.workbook.sheets[s.selectedSheetIndex]?.name ||
    s.workbook.sheets[0]?.name ||
    '';
  return [
    sanitizeFirestoreId(s.id),
    getSnapshotReportDateKey(s),
    sheetName,
    s.isBaseline ? '1' : '0',
    s.workbook.fileName,
    s.workbook.fileSize,
    s.criteria?.positionColLetter || 'C',
    s.criteria?.quantityColLetter || 'L',
    s.criteria?.dateColLetter || 'S',
  ].join(':');
}

export function computeSorterSnapshotHash(s: SorterSavedSnapshot): string {
  const sheetName =
    s.workbook.sheets[s.selectedSheetIndex]?.name ||
    s.workbook.sheets[0]?.name ||
    '';
  const cloudBuckets = s.cloudBuckets || [];
  const cloudSamples = s.cloudSampleRows || [];
  const hasCde =
    !s.isCloudCompact ||
    (cloudBuckets.length === 0 && cloudSamples.length === 0) ||
    cloudBuckets.some(
      (b) => b.st !== undefined || b.es !== undefined || b.v !== undefined
    ) ||
    cloudSamples.some(
      (r) => r.st !== undefined || r.es !== undefined || r.v !== undefined
    );
  return [
    sanitizeFirestoreId(s.id),
    s.extractedDate,
    sheetName,
    s.workbook.fileName,
    s.workbook.fileSize,
    s.criteria.colFLetter,
    s.criteria.colGLetter,
    s.criteria.colHLetter,
    s.criteria.dateColLetter,
    s.criteria.hasHeaderRow ? '1' : '0',
    s.criteria.referenceMode,
    hasCde ? 'cde1' : 'cde0',
  ].join(':');
}

export function compactSorterSnapshotForCloud(
  snapshot: SorterSavedSnapshot,
  panelId: string,
  ownerUid: string
): Omit<CloudSorterSnapshotDoc, 'createdAt' | 'updatedAt'> {
  const sheet =
    snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
    snapshot.workbook.sheets[0];

  const { buckets, sampleRows, headers, maxFileTimestampMs } =
    buildSorterCloudPayloadData(snapshot);

  const rawFileSize = Number(snapshot.workbook.fileSize);
  const payload: Omit<CloudSorterSnapshotDoc, 'createdAt' | 'updatedAt'> = {
    id: sanitizeFirestoreId(snapshot.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    label: nonEmptyTrimmed(snapshot.label || snapshot.workbook.fileName, 'Sorter', 200),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'sorter.xlsx', 200),
    fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
    extension: nonEmptyTrimmed(snapshot.workbook.extension, 'xlsx', 20),
    sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
    hasDetectedHeader: Boolean(snapshot.criteria.hasHeaderRow),
    extractedDate: nonEmptyTrimmed(getSorterReportDateKey(snapshot), getTodayIsoDate(), 20),
    extractedAtIso: nonEmptyTrimmed(snapshot.extractedAtIso, new Date().toISOString(), 50),
    colFLetter: nonEmptyTrimmed(snapshot.criteria.colFLetter, 'F', 10),
    colGLetter: nonEmptyTrimmed(snapshot.criteria.colGLetter, 'G', 10),
    colHLetter: nonEmptyTrimmed(snapshot.criteria.colHLetter, 'H', 10),
    dateColLetter: String(snapshot.criteria.dateColLetter || '').trim().slice(0, 10),
    colFHeader: String(headers.f || 'Coluna F').slice(0, 120),
    colGHeader: String(headers.g || 'Coluna G').slice(0, 120),
    colHHeader: String(headers.h || 'Coluna H').slice(0, 120),
    dateHeader: String(headers.d || 'Data').slice(0, 120),
    referenceMode: snapshot.criteria.referenceMode === 'file_max' ? 'file_max' : 'now',
    maxFileDateIso:
      maxFileTimestampMs && Number.isFinite(maxFileTimestampMs)
        ? new Date(maxFileTimestampMs).toISOString().slice(0, 35)
        : '',
    buckets,
    sampleRows,
  };

  try {
    let approxBytes = JSON.stringify(payload).length;
    if (approxBytes > 850_000 && payload.sampleRows.length > 50) {
      payload.sampleRows = payload.sampleRows.slice(0, 50);
      approxBytes = JSON.stringify(payload).length;
    }
    if (approxBytes > 880_000) {
      payload.sampleRows = [];
    }
  } catch {
    payload.sampleRows = [];
  }

  return payload;
}

export function rehydrateCloudSorterSnapshot(
  data: CloudSorterSnapshotDoc
): SorterSavedSnapshot {
  const maxFileTimestampMs = data.maxFileDateIso
    ? Date.parse(data.maxFileDateIso)
    : null;

  const criteria: SorterCriteriaConfig = {
    colFLetter: data.colFLetter || 'F',
    colGLetter: data.colGLetter || 'G',
    colHLetter: data.colHLetter || 'H',
    dateColLetter: data.dateColLetter || '',
    hasHeaderRow: Boolean(data.hasDetectedHeader),
    referenceMode: data.referenceMode === 'file_max' ? 'file_max' : 'now',
  };

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: (data.sampleRows || []).length,
    colCount: 19,
    rows: [],
    hasDetectedHeader: Boolean(data.hasDetectedHeader),
    isCloudCompact: true,
    detectedMaxCalendarDate: data.extractedDate || null,
  };

  return {
    id: data.id,
    label: data.label,
    extractedDate: detectIsoDateFromFilename(data.fileName) || data.extractedDate,
    extractedAtIso: data.extractedAtIso,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.extractedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    criteria,
    maxFileTimestampMs:
      maxFileTimestampMs && Number.isFinite(maxFileTimestampMs)
        ? maxFileTimestampMs
        : null,
    cloudBuckets: data.buckets || [],
    cloudSampleRows: data.sampleRows || [],
    cloudHeaders: {
      f: data.colFHeader || `Coluna ${criteria.colFLetter}`,
      g: data.colGHeader || `Coluna ${criteria.colGLetter}`,
      h: data.colHHeader || `Coluna ${criteria.colHLetter}`,
      d: data.dateHeader || (criteria.dateColLetter ? `Coluna ${criteria.dateColLetter}` : 'Sem data'),
    },
    isCloudCompact: true,
  };
}

export async function loadCloudSorterSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudSorterLoadResult> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);

  const panelSnap = await readPanelDocSmart(safePanelId, forceServer);

  if (!panelSnap.exists()) {
    return {
      exists: false,
      isPublished: false,
      ownerUid: null,
      snapshots: [],
    };
  }

  const panelData = panelSnap.data() as {
    isPublished?: boolean;
    ownerUid?: string;
  };

  const sorterPath = `panels/${safePanelId}/sorterSnapshots`;
  const sorterQuery = query(
    collection(db, 'panels', safePanelId, 'sorterSnapshots'),
    where('isPublished', '==', true)
  );

  const snapList = await readDocsSmart(sorterQuery, sorterPath, forceServer);

  const rehydrated: SorterSavedSnapshot[] = [];
  snapList.forEach((docSnap) => {
    const raw = docSnap.data() as CloudSorterSnapshotDoc;
    rehydrated.push(rehydrateCloudSorterSnapshot(raw));
  });

  rehydrated.sort((a, b) => {
    const d = a.extractedDate.localeCompare(b.extractedDate);
    if (d !== 0) return d;
    return a.extractedAtIso.localeCompare(b.extractedAtIso);
  });

  return {
    exists: true,
    isPublished: Boolean(panelData.isPublished),
    ownerUid: panelData.ownerUid || null,
    snapshots: rehydrated,
  };
}

export function subscribeCloudSorterSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  onUpdate: (result: CloudSorterLoadResult) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const panelPath = `panels/${safePanelId}`;
  const sorterPath = `panels/${safePanelId}/sorterSnapshots`;
  const panelRef = doc(db, 'panels', safePanelId);
  const sorterQuery = query(
    collection(db, 'panels', safePanelId, 'sorterSnapshots'),
    where('isPublished', '==', true)
  );

  let latestPanelExists = false;
  let latestPanelData: { isPublished?: boolean; ownerUid?: string } = {};
  let latestSnapshots: SorterSavedSnapshot[] = [];
  let panelReady = false;
  let snapsReady = false;
  let emitTimer: ReturnType<typeof setTimeout> | null = null;

  const scheduleEmit = () => {
    if (!panelReady || !snapsReady) return;
    if (emitTimer) clearTimeout(emitTimer);
    emitTimer = setTimeout(() => {
      emitTimer = null;
      if (!latestPanelExists) {
        onUpdate({
          exists: false,
          isPublished: false,
          ownerUid: null,
          snapshots: [],
        });
        return;
      }
      onUpdate({
        exists: true,
        isPublished: Boolean(latestPanelData.isPublished),
        ownerUid: latestPanelData.ownerUid || null,
        snapshots: latestSnapshots,
      });
    }, 120);
  };

  const unsubPanel = onSnapshot(
    panelRef,
    (snap) => {
      panelReady = true;
      latestPanelExists = snap.exists();
      latestPanelData = snap.exists() ? (snap.data() as typeof latestPanelData) : {};
      scheduleEmit();
    },
    (err) => {
      try {
        handleFirestoreError(err, OperationType.GET, panelPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  const unsubSnaps = onSnapshot(
    sorterQuery,
    (snapList) => {
      snapsReady = true;
      const rehydrated: SorterSavedSnapshot[] = [];
      snapList.forEach((docSnap) => {
        const raw = docSnap.data() as CloudSorterSnapshotDoc;
        rehydrated.push(rehydrateCloudSorterSnapshot(raw));
      });
      rehydrated.sort((a, b) => {
        const d = a.extractedDate.localeCompare(b.extractedDate);
        if (d !== 0) return d;
        return a.extractedAtIso.localeCompare(b.extractedAtIso);
      });
      latestSnapshots = rehydrated;
      scheduleEmit();
    },
    (err) => {
      try {
        handleFirestoreError(err, OperationType.LIST, sorterPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  return () => {
    if (emitTimer) clearTimeout(emitTimer);
    unsubPanel();
    unsubSnaps();
  };
}

export async function publishSorterSnapshotsToCloud(
  panelId: string,
  snapshots: SorterSavedSnapshot[],
  ownerUid: string,
  previousHashes?: Map<string, string>
): Promise<Map<string, string>> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  invalidatePanelDocCache(safePanelId);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid);
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);

  if (isFirestoreQuotaExceeded()) {
    handleFirestoreError(
      new Error('Quota limit exceeded (resource-exhausted)'),
      OperationType.WRITE,
      panelPath
    );
  }

  const panelSnap = await readDocSmart(panelRef, panelPath, false);

  if (!panelSnap.exists()) {
    try {
      await setDoc(panelRef, {
        id: safePanelId,
        ownerUid: safeOwnerUid,
        isPublished: true,
        baselineSnapshotId: '',
        latestSnapshotId: '',
        snapshotCount: 0,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, panelPath);
    }
  } else {
    try {
      await updateDoc(panelRef, {
        isPublished: true,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, panelPath);
    }
  }

  const sorterPath = `panels/${safePanelId}/sorterSnapshots`;
  let existingDocs;
  try {
    existingDocs = await getDocs(
      collection(db, 'panels', safePanelId, 'sorterSnapshots')
    );
  } catch {
    try {
      existingDocs = await getDocs(
        query(
          collection(db, 'panels', safePanelId, 'sorterSnapshots'),
          where('isPublished', '==', true)
        )
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, sorterPath);
    }
  }

  const existingIds = new Set<string>();
  existingDocs.forEach((d) => existingIds.add(d.id));

  const targetIds = new Set<string>();
  const publishedHashes = new Map<string, string>();

  for (const snap of snapshots) {
    const snapId = sanitizeFirestoreId(snap.id);
    const snapHash = computeSorterSnapshotHash(snap);
    targetIds.add(snapId);
    publishedHashes.set(snapId, snapHash);

    if (existingIds.has(snapId) && previousHashes?.get(snapId) === snapHash) {
      continue;
    }

    const summaryDoc = buildHistoricoTotaisForSorter(snap, safePanelId, safeOwnerUid);
    await saveHistoricoTotaisToCloud(summaryDoc);
  }

  for (const oldId of existingIds) {
    if (!targetIds.has(oldId)) {
      const oldPath = `panels/${safePanelId}/sorterSnapshots/${oldId}`;
      try {
        await deleteDoc(doc(db, 'panels', safePanelId, 'sorterSnapshots', oldId));
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, oldPath);
      }
    }
  }

  return publishedHashes;
}

export async function clearCloudSorterSnapshots(panelId: string): Promise<void> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);

  let panelSnap;
  try {
    panelSnap = await getDocFromServer(panelRef);
  } catch {
    try {
      panelSnap = await getDoc(panelRef);
    } catch (error) {
      handleFirestoreError(error, OperationType.GET, panelPath);
    }
  }
  if (!panelSnap.exists()) return;

  const sorterPath = `panels/${safePanelId}/sorterSnapshots`;
  let existingDocs;
  try {
    existingDocs = await getDocsFromServer(
      collection(db, 'panels', safePanelId, 'sorterSnapshots')
    );
  } catch {
    try {
      existingDocs = await getDocs(
        query(
          collection(db, 'panels', safePanelId, 'sorterSnapshots'),
          where('isPublished', '==', true)
        )
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, sorterPath);
    }
  }

  for (const d of existingDocs.docs) {
    try {
      await deleteDoc(d.ref);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `${sorterPath}/${d.id}`);
    }
  }

  try {
    await updateDoc(panelRef, {
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, panelPath);
  }
}

// ---------------------------------------------------------------------------
// ESTOQUE GERAL (Relatório de Estoque CDA + De/Para) Cloud Sync
// ---------------------------------------------------------------------------

export interface CloudGeneralStockReportDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  label: string;
  fileName: string;
  fileSize: number;
  extension: string;
  sheetName: string;
  selectedSheetIndex: number;
  detectedDate: string;
  uploadedAtIso: string;
  colPosHeader: string;
  colLHeader: string;
  colMHeader: string;
  colNHeader: string;
  buckets: GeneralStockCloudBucket[];
  sampleRows: GeneralStockCloudSampleRow[];
}

export interface CloudGeneralStockMappingRule {
  v: string;
  k: string;
  ck: string;
  c: string;
  rc: string;
}

export interface CloudGeneralStockMappingDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  fileName: string;
  sheetName: string;
  uploadedAtIso: string;
  ignoredRowsCount: number;
  rules?: CloudGeneralStockMappingRule[];
  packedRules?: string[];
  chunkIndex?: number;
  totalChunks?: number;
}

export interface CloudGeneralStockLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  reports: GeneralStockFileRecord[];
  mapping: GeneralStockMappingConfig | null;
}

export function computeGeneralStockMappingHash(
  mapping: GeneralStockMappingConfig | null
): string {
  if (!mapping) return 'none';
  return [
    sanitizeFirestoreId(mapping.id),
    mapping.fileName,
    mapping.sheetName,
    mapping.uploadedAtIso,
    mapping.rules.length,
  ].join(':');
}

export function computeGeneralStockReportHash(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null
): string {
  const sheetName =
    report.workbook.sheets[report.selectedSheetIndex]?.name ||
    report.workbook.sheets[0]?.name ||
    '';
  return [
    sanitizeFirestoreId(report.id),
    getReportDefaultIsoDate(report),
    sheetName,
    report.selectedSheetIndex,
    report.workbook.fileName,
    report.workbook.fileSize,
    computeGeneralStockMappingHash(mapping),
  ].join(':');
}

const MAX_MAPPING_CHUNK_BYTES = 720_000;

export function compactGeneralStockMappingChunksForCloud(
  mapping: GeneralStockMappingConfig,
  panelId: string,
  ownerUid: string
): Omit<CloudGeneralStockMappingDoc, 'createdAt' | 'updatedAt'>[] {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid);
  const fileName = nonEmptyTrimmed(mapping.fileName, 'de_para.xlsx', 200);
  const sheetName = nonEmptyTrimmed(mapping.sheetName, 'ENDEREÇOS', 120);
  const uploadedAtIso = nonEmptyTrimmed(mapping.uploadedAtIso, new Date().toISOString(), 50);
  const ignoredRowsCount =
    Number.isFinite(mapping.ignoredRowsCount) && mapping.ignoredRowsCount >= 0
      ? mapping.ignoredRowsCount
      : 0;

  const packedChunks: string[][] = [];
  let currentChunk: string[] = [];
  let currentBytes = 0;

  for (const r of mapping.rules) {
    const variation = nonEmptyTrimmed(r.variation, r.normalizedKey || 'POS', 100).replace(
      /\t/g,
      ' '
    );
    const category = nonEmptyTrimmed(r.category, 'Posição de estoque', 40).replace(/\t/g, ' ');
    const entry = `${variation}\t${category}`;
    const entryBytes = entry.length + 4;
    if (currentChunk.length > 0 && currentBytes + entryBytes > MAX_MAPPING_CHUNK_BYTES) {
      packedChunks.push(currentChunk);
      currentChunk = [];
      currentBytes = 0;
    }
    currentChunk.push(entry);
    currentBytes += entryBytes;
  }
  if (currentChunk.length > 0 || packedChunks.length === 0) {
    packedChunks.push(currentChunk);
  }

  const totalChunks = packedChunks.length;
  return packedChunks.map((packedRules, idx) => ({
    id: idx === 0 ? 'current' : `current_p${idx}`,
    panelId: safePanelId,
    ownerUid: safeOwnerUid,
    isPublished: true,
    fileName,
    sheetName,
    uploadedAtIso,
    ignoredRowsCount,
    rules: [],
    packedRules,
    chunkIndex: idx,
    totalChunks,
  }));
}

export function compactGeneralStockMappingForCloud(
  mapping: GeneralStockMappingConfig,
  panelId: string,
  ownerUid: string
): Omit<CloudGeneralStockMappingDoc, 'createdAt' | 'updatedAt'> {
  return compactGeneralStockMappingChunksForCloud(mapping, panelId, ownerUid)[0]!;
}

export function rehydrateCloudGeneralStockMapping(
  data: CloudGeneralStockMappingDoc
): GeneralStockMappingConfig {
  return rehydrateCloudGeneralStockMappings([data])!;
}

export function rehydrateCloudGeneralStockMappings(
  docs: CloudGeneralStockMappingDoc[]
): GeneralStockMappingConfig | null {
  if (!docs || docs.length === 0) return null;

  const sortedDocs = [...docs].sort((a, b) => {
    const ai =
      typeof a.chunkIndex === 'number'
        ? a.chunkIndex
        : a.id === 'current'
          ? 0
          : Number(a.id.replace(/^current_p/, '')) || 0;
    const bi =
      typeof b.chunkIndex === 'number'
        ? b.chunkIndex
        : b.id === 'current'
          ? 0
          : Number(b.id.replace(/^current_p/, '')) || 0;
    return ai - bi;
  });

  const primary = sortedDocs[0]!;
  const rules: GeneralStockMappingRule[] = [];

  for (const data of sortedDocs) {
    if (Array.isArray(data.packedRules) && data.packedRules.length > 0) {
      for (const packed of data.packedRules) {
        if (typeof packed !== 'string') continue;
        const tabIdx = packed.indexOf('\t');
        if (tabIdx <= 0) continue;
        const variation = packed.slice(0, tabIdx);
        const rawCat = packed.slice(tabIdx + 1);
        const cat = normalizeCategoryName(rawCat);
        if (!cat) continue;
        rules.push({
          variation,
          normalizedKey: normalizePlainText(variation),
          compactKey: normalizeCompactKey(variation),
          category: cat,
          rawCategory: rawCat || cat,
        });
      }
    } else if (Array.isArray(data.rules) && data.rules.length > 0) {
      for (const r of data.rules) {
        const cat = normalizeCategoryName(r.c);
        if (!cat) continue;
        rules.push({
          variation: r.v,
          normalizedKey: r.k || normalizePlainText(r.v),
          compactKey: r.ck || normalizeCompactKey(r.v),
          category: cat,
          rawCategory: r.rc || cat,
        });
      }
    }
  }

  if (rules.length === 0) return null;

  return {
    id: primary.id || 'current',
    fileName: primary.fileName || 'Gestão - Posições Transitórias',
    sheetName: primary.sheetName || 'ENDEREÇOS',
    uploadedAtIso: primary.uploadedAtIso || new Date().toISOString(),
    rules,
    ignoredRowsCount: primary.ignoredRowsCount || 0,
  };
}

export function compactGeneralStockReportForCloud(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  panelId: string,
  ownerUid: string
): Omit<CloudGeneralStockReportDoc, 'createdAt' | 'updatedAt'> {
  const sheet =
    report.workbook.sheets[report.selectedSheetIndex] || report.workbook.sheets[0];

  const { headers, buckets, sampleRows } = buildGeneralStockCloudPayloadData(
    report,
    mapping
  );

  const rawFileSize = Number(report.workbook.fileSize);
  const detectedDate = nonEmptyTrimmed(
    getReportDefaultIsoDate(report),
    getTodayIsoDate(),
    20
  );

  const payload: Omit<CloudGeneralStockReportDoc, 'createdAt' | 'updatedAt'> = {
    id: sanitizeFirestoreId(report.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    label: nonEmptyTrimmed(report.label || report.workbook.fileName, 'Estoque Geral', 200),
    fileName: nonEmptyTrimmed(report.workbook.fileName, 'relatorio_cda.xlsx', 200),
    fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
    extension: nonEmptyTrimmed(report.workbook.extension, 'xlsx', 20),
    sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
    selectedSheetIndex:
      Number.isFinite(report.selectedSheetIndex) && report.selectedSheetIndex >= 0
        ? report.selectedSheetIndex
        : 0,
    detectedDate,
    uploadedAtIso: nonEmptyTrimmed(report.uploadedAtIso, new Date().toISOString(), 50),
    colPosHeader: String(headers.pos || 'Posição').slice(0, 120),
    colLHeader: String(headers.colL || 'Coluna L').slice(0, 120),
    colMHeader: String(headers.colM || 'Coluna M').slice(0, 120),
    colNHeader: String(headers.colN || 'Diferença').slice(0, 120),
    buckets: buckets.slice(0, 5000),
    sampleRows: sampleRows.slice(0, 500),
  };

  try {
    let approxBytes = JSON.stringify(payload).length;
    if (approxBytes > 850_000 && payload.sampleRows.length > 50) {
      payload.sampleRows = payload.sampleRows.slice(0, 50);
      approxBytes = JSON.stringify(payload).length;
    }
    if (approxBytes > 880_000) {
      payload.sampleRows = [];
    }
  } catch {
    payload.sampleRows = [];
  }

  return payload;
}

export function rehydrateCloudGeneralStockReport(
  data: CloudGeneralStockReportDoc
): GeneralStockFileRecord {
  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: (data.sampleRows || []).length,
    colCount: 14,
    rows: [],
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: data.detectedDate || null,
  };

  return {
    id: data.id,
    label: data.label,
    uploadedAtIso: data.uploadedAtIso,
    detectedDate: detectIsoDateFromFilename(data.fileName) || data.detectedDate,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.uploadedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    cloudBuckets: data.buckets || [],
    cloudSampleRows: data.sampleRows || [],
    cloudHeaders: {
      pos: data.colPosHeader || 'Posição',
      colL: data.colLHeader || 'Coluna L',
      colM: data.colMHeader || 'Coluna M',
      colN: data.colNHeader || 'Diferença',
    },
    isCloudCompact: true,
  };
}

export async function loadCloudGeneralStock(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudGeneralStockLoadResult> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);

  const panelSnap = await readPanelDocSmart(safePanelId, forceServer);

  if (!panelSnap.exists()) {
    return {
      exists: false,
      isPublished: false,
      ownerUid: null,
      reports: [],
      mapping: null,
    };
  }

  const panelData = panelSnap.data() as {
    isPublished?: boolean;
    ownerUid?: string;
  };

  const reportsPath = `panels/${safePanelId}/generalStockReports`;
  const reportsQuery = query(
    collection(db, 'panels', safePanelId, 'generalStockReports'),
    where('isPublished', '==', true)
  );
  const mappingsPath = `panels/${safePanelId}/generalStockMappings`;
  const mappingsQuery = query(
    collection(db, 'panels', safePanelId, 'generalStockMappings'),
    where('isPublished', '==', true)
  );

  const [reportDocs, mappingDocs] = await Promise.all([
    readDocsSmart(reportsQuery, reportsPath, forceServer),
    readDocsSmart(mappingsQuery, mappingsPath, forceServer).catch(() => null),
  ]);

  const reports: GeneralStockFileRecord[] = [];
  reportDocs.forEach((docSnap) => {
    const rehydrated = rehydrateCloudGeneralStockReport(
      docSnap.data() as CloudGeneralStockReportDoc
    );
    if (!isInvalidLegacyGeneralDemoReport(rehydrated)) {
      reports.push(rehydrated);
    }
  });
  const sortedReports = sortGeneralStockFilesChronologically(reports);

  const rawMappings: CloudGeneralStockMappingDoc[] = [];
  if (mappingDocs) {
    mappingDocs.forEach((docSnap) => {
      rawMappings.push({
        ...(docSnap.data() as CloudGeneralStockMappingDoc),
        id: docSnap.id,
      });
    });
  }
  const loadedMapping = rehydrateCloudGeneralStockMappings(rawMappings);

  return {
    exists: true,
    isPublished: Boolean(panelData.isPublished),
    ownerUid: panelData.ownerUid || null,
    reports: sortedReports,
    mapping: loadedMapping,
  };
}

export function subscribeCloudGeneralStock(
  panelId: string = DEFAULT_PANEL_ID,
  onUpdate: (result: CloudGeneralStockLoadResult) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const panelPath = `panels/${safePanelId}`;
  const reportsPath = `panels/${safePanelId}/generalStockReports`;
  const mappingsPath = `panels/${safePanelId}/generalStockMappings`;
  const panelRef = doc(db, 'panels', safePanelId);
  const reportsQuery = query(
    collection(db, 'panels', safePanelId, 'generalStockReports'),
    where('isPublished', '==', true)
  );
  const mappingsQuery = query(
    collection(db, 'panels', safePanelId, 'generalStockMappings'),
    where('isPublished', '==', true)
  );

  let latestPanelExists = false;
  let latestPanelData: { isPublished?: boolean; ownerUid?: string } = {};
  let latestReports: GeneralStockFileRecord[] = [];
  let latestMapping: GeneralStockMappingConfig | null = null;
  let panelReady = false;
  let reportsReady = false;
  let mappingsReady = false;
  let emitTimer: ReturnType<typeof setTimeout> | null = null;

  const scheduleEmit = () => {
    if (!panelReady || !reportsReady || !mappingsReady) return;
    if (emitTimer) clearTimeout(emitTimer);
    emitTimer = setTimeout(() => {
      emitTimer = null;
      if (!latestPanelExists) {
        onUpdate({
          exists: false,
          isPublished: false,
          ownerUid: null,
          reports: [],
          mapping: null,
        });
        return;
      }
      onUpdate({
        exists: true,
        isPublished: Boolean(latestPanelData.isPublished),
        ownerUid: latestPanelData.ownerUid || null,
        reports: latestReports,
        mapping: latestMapping,
      });
    }, 120);
  };

  const unsubPanel = onSnapshot(
    panelRef,
    (snap) => {
      panelReady = true;
      latestPanelExists = snap.exists();
      latestPanelData = snap.exists() ? (snap.data() as typeof latestPanelData) : {};
      scheduleEmit();
    },
    (err) => {
      try {
        handleFirestoreError(err, OperationType.GET, panelPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  const unsubReports = onSnapshot(
    reportsQuery,
    (snapList) => {
      reportsReady = true;
      const list: GeneralStockFileRecord[] = [];
      snapList.forEach((docSnap) => {
        list.push(
          rehydrateCloudGeneralStockReport(docSnap.data() as CloudGeneralStockReportDoc)
        );
      });
      latestReports = sortGeneralStockFilesChronologically(list);
      scheduleEmit();
    },
    (err) => {
      try {
        handleFirestoreError(err, OperationType.LIST, reportsPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  const unsubMappings = onSnapshot(
    mappingsQuery,
    (snapList) => {
      mappingsReady = true;
      const rawMappings: CloudGeneralStockMappingDoc[] = [];
      snapList.forEach((docSnap) => {
        rawMappings.push({
          ...(docSnap.data() as CloudGeneralStockMappingDoc),
          id: docSnap.id,
        });
      });
      latestMapping = rehydrateCloudGeneralStockMappings(rawMappings);
      scheduleEmit();
    },
    (err) => {
      mappingsReady = true;
      scheduleEmit();
      try {
        handleFirestoreError(err, OperationType.LIST, mappingsPath);
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(err)));
      }
    }
  );

  return () => {
    if (emitTimer) clearTimeout(emitTimer);
    unsubPanel();
    unsubReports();
    unsubMappings();
  };
}

export async function publishGeneralStockToCloud(
  panelId: string,
  reports: GeneralStockFileRecord[],
  mapping: GeneralStockMappingConfig | null,
  ownerUid: string,
  previousReportHashes?: Map<string, string>,
  previousMappingHash?: string
): Promise<{ reportHashes: Map<string, string>; mappingHash: string }> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  invalidatePanelDocCache(safePanelId);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid);
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);

  if (isFirestoreQuotaExceeded()) {
    handleFirestoreError(
      new Error('Quota limit exceeded (resource-exhausted)'),
      OperationType.WRITE,
      panelPath
    );
  }

  const panelSnap = await readDocSmart(panelRef, panelPath, false);

  if (!panelSnap.exists()) {
    try {
      await setDoc(panelRef, {
        id: safePanelId,
        ownerUid: safeOwnerUid,
        isPublished: true,
        baselineSnapshotId: '',
        latestSnapshotId: '',
        snapshotCount: 0,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, panelPath);
    }
  } else {
    try {
      await updateDoc(panelRef, {
        isPublished: true,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, panelPath);
    }
  }

  // 1. Sync De/Para mapping
  const mappingsPath = `panels/${safePanelId}/generalStockMappings`;
  let existingMappingDocs;
  try {
    existingMappingDocs = await getDocs(
      collection(db, 'panels', safePanelId, 'generalStockMappings')
    );
  } catch {
    try {
      existingMappingDocs = await getDocs(
        query(
          collection(db, 'panels', safePanelId, 'generalStockMappings'),
          where('isPublished', '==', true)
        )
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, mappingsPath);
    }
  }

  const existingMappingIds = new Set<string>();
  existingMappingDocs.forEach((d) => existingMappingIds.add(d.id));
  const nextMappingHash = computeGeneralStockMappingHash(mapping);

  if (mapping && mapping.rules.length > 0) {
    const mapChunks = compactGeneralStockMappingChunksForCloud(
      mapping,
      safePanelId,
      safeOwnerUid
    );
    const keepIds = new Set(mapChunks.map((c) => c.id));
    const allChunksExist = mapChunks.every((c) => existingMappingIds.has(c.id));
    const mappingUnchanged =
      allChunksExist &&
      existingMappingIds.size === keepIds.size &&
      Boolean(previousMappingHash) &&
      previousMappingHash === nextMappingHash;

    if (!mappingUnchanged) {
      for (const mapPayload of mapChunks) {
        const mapRef = doc(db, 'panels', safePanelId, 'generalStockMappings', mapPayload.id);
        const mapPath = `${mappingsPath}/${mapPayload.id}`;
        try {
          await setDoc(mapRef, {
            ...mapPayload,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        } catch (error) {
          handleFirestoreError(error, OperationType.WRITE, mapPath);
        }
      }
    }
    for (const oldId of existingMappingIds) {
      if (!keepIds.has(oldId)) {
        try {
          await deleteDoc(doc(db, 'panels', safePanelId, 'generalStockMappings', oldId));
        } catch (error) {
          handleFirestoreError(error, OperationType.DELETE, `${mappingsPath}/${oldId}`);
        }
      }
    }
  } else {
    for (const oldId of existingMappingIds) {
      try {
        await deleteDoc(doc(db, 'panels', safePanelId, 'generalStockMappings', oldId));
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, `${mappingsPath}/${oldId}`);
      }
    }
  }

  // 2. Sync Relatório de Estoque CDA reports
  const reportsPath = `panels/${safePanelId}/generalStockReports`;
  let existingReportDocs;
  try {
    existingReportDocs = await getDocs(
      collection(db, 'panels', safePanelId, 'generalStockReports')
    );
  } catch {
    try {
      existingReportDocs = await getDocs(
        query(
          collection(db, 'panels', safePanelId, 'generalStockReports'),
          where('isPublished', '==', true)
        )
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, reportsPath);
    }
  }

  const existingIds = new Set<string>();
  existingReportDocs.forEach((d) => existingIds.add(d.id));

  const targetIds = new Set<string>();
  const reportHashes = new Map<string, string>();

  for (const rep of reports) {
    const repId = sanitizeFirestoreId(rep.id);
    const repHash = computeGeneralStockReportHash(rep, mapping);
    targetIds.add(repId);
    reportHashes.set(repId, repHash);

    if (existingIds.has(repId) && previousReportHashes?.get(repId) === repHash) {
      continue;
    }

    const summaryDoc = buildHistoricoTotaisForGeneralStock(rep, mapping, safePanelId, safeOwnerUid);
    await saveHistoricoTotaisToCloud(summaryDoc);
  }

  for (const oldId of existingIds) {
    if (!targetIds.has(oldId)) {
      try {
        await deleteDoc(doc(db, 'panels', safePanelId, 'generalStockReports', oldId));
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, `${reportsPath}/${oldId}`);
      }
    }
  }

  return {
    reportHashes,
    mappingHash: computeGeneralStockMappingHash(mapping),
  };
}

export async function clearCloudGeneralStockReports(panelId: string): Promise<void> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const panelPath = `panels/${safePanelId}`;
  const panelRef = doc(db, 'panels', safePanelId);

  let panelSnap;
  try {
    panelSnap = await getDocFromServer(panelRef);
  } catch {
    try {
      panelSnap = await getDoc(panelRef);
    } catch (error) {
      handleFirestoreError(error, OperationType.GET, panelPath);
    }
  }
  if (!panelSnap.exists()) return;

  const reportsPath = `panels/${safePanelId}/generalStockReports`;
  let existingDocs;
  try {
    existingDocs = await getDocsFromServer(
      collection(db, 'panels', safePanelId, 'generalStockReports')
    );
  } catch {
    try {
      existingDocs = await getDocs(
        query(
          collection(db, 'panels', safePanelId, 'generalStockReports'),
          where('isPublished', '==', true)
        )
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, reportsPath);
    }
  }

  for (const d of existingDocs.docs) {
    try {
      await deleteDoc(d.ref);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `${reportsPath}/${d.id}`);
    }
  }

  try {
    await updateDoc(panelRef, {
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, panelPath);
  }
}

// ============================================================================
// COLEÇÃO historico_totais (Resumos consolidados sem linhas brutas de planilha)
// ============================================================================

export function buildHistoricoTotaisForGeneralStock(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  panelId: string = DEFAULT_PANEL_ID,
  ownerUid: string = ''
): HistoricoTotaisDoc {
  const analytics = extractGeneralStockReportAnalytics(report, mapping);
  const data = getEffectiveAnalyticsIsoDate(report, analytics) || getTodayIsoDate();
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeId = sanitizeFirestoreId(`estoque_geral_${data}_${report.id}`).slice(0, 128);

  const totaisPorPrazo: HistoricoTotaisPrazo = {
    ate48h: analytics.deadlineTiers?.decision48h.totalL ?? 0,
    ate1semana: analytics.deadlineTiers?.critical7d.totalL ?? 0,
    acima1semana: analytics.deadlineTiers?.adjustableOver7d.totalL ?? 0,
    semData: 0,
  };

  const porFaseSetor: Record<string, HistoricoTotaisFaseSetorItem> = {};
  for (const cat of analytics.categories) {
    porFaseSetor[cat.category] = {
      nome: cat.category,
      onHand: cat.totalL,
      allocated: cat.totalM,
      qtyAlocavel: cat.diff,
      total: cat.totalL,
    };
  }

  return {
    id: safeId,
    data,
    nomeAba: 'ESTOQUE GERAL',
    abaId: 'estoque_geral',
    panelId: safePanelId,
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    uploadedAtIso: report.uploadedAtIso || new Date().toISOString(),
    fileName: nonEmptyTrimmed(report.workbook.fileName, 'relatorio_cda.xlsx', 200),
    fileSize: Number.isFinite(report.workbook.fileSize) && report.workbook.fileSize >= 0 ? report.workbook.fileSize : 0,
    onHand: analytics.totals.totalL,
    allocated: analytics.totals.totalM,
    qtyAlocavel: analytics.totals.diff,
    totaisPorPrazo,
    porFaseSetor,
  };
}

export function buildHistoricoTotaisForSorter(
  snapshot: SorterSavedSnapshot,
  panelId: string = DEFAULT_PANEL_ID,
  ownerUid: string = ''
): HistoricoTotaisDoc {
  const analytics = extractSorterAnalytics(snapshot, { selectedSorter: 'ALL', selectedDateKeys: [] });
  const data = getSorterReportDateKey(snapshot) || getTodayIsoDate();
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeId = sanitizeFirestoreId(`sorter_${data}_${snapshot.id}`).slice(0, 128);

  const porFaseSetor: Record<string, HistoricoTotaisFaseSetorItem> = {};
  for (const s of analytics.bySetor || []) {
    porFaseSetor[s.setor] = {
      nome: s.setor,
      onHand: s.totalF,
      allocated: s.totalG,
      qtyAlocavel: s.diff,
      total: s.diff,
      ate48h: s.decision48h?.diff ?? 0,
      ate1semana: s.critical7d?.diff ?? 0,
      acima1semana: s.adjustableOver7d?.diff ?? 0,
    };
  }
  for (const s of analytics.bySorter || []) {
    if (!porFaseSetor[s.sorter]) {
      porFaseSetor[s.sorter] = {
        nome: s.sorter,
        onHand: s.totalF,
        allocated: s.totalG,
        qtyAlocavel: s.diff,
        total: s.diff,
        ate48h: s.decision48h?.diff ?? 0,
        ate1semana: s.critical7d?.diff ?? 0,
        acima1semana: s.adjustableOver7d?.diff ?? 0,
      };
    }
  }

  return {
    id: safeId,
    data,
    nomeAba: 'SORTER',
    abaId: 'sorter',
    panelId: safePanelId,
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    uploadedAtIso: snapshot.extractedAtIso || new Date().toISOString(),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'sorter.xlsx', 200),
    fileSize: Number.isFinite(snapshot.workbook.fileSize) && snapshot.workbook.fileSize >= 0 ? snapshot.workbook.fileSize : 0,
    onHand: analytics.geral.totalF,
    allocated: analytics.geral.totalG,
    qtyAlocavel: analytics.geral.diff,
    totaisPorPrazo: {
      ate48h: analytics.geral.decision48h?.diff ?? 0,
      ate1semana: analytics.geral.critical7d?.diff ?? 0,
      acima1semana: analytics.geral.adjustableOver7d?.diff ?? 0,
      semData: analytics.geral.undated?.diff ?? 0,
    },
    porFaseSetor,
  };
}

export function buildHistoricoTotaisForPicking(
  snapshot: SavedSnapshot,
  panelId: string = DEFAULT_PANEL_ID,
  ownerUid: string = ''
): HistoricoTotaisDoc {
  const ext = extractTransientDataForSnapshot(snapshot);
  const reportDate = getSnapshotReportDateKey(snapshot) || snapshot.extractedDate || getTodayIsoDate();
  const data = getSnapshotCutoffDateKey(snapshot) || reportDate;
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeId = sanitizeFirestoreId(`inventario_${reportDate}_${snapshot.id}`).slice(0, 128);

  const records = ext?.records || [];
  let onHand = 0;
  let ate48h = 0;
  let ate1semana = 0;
  let acima1semana = 0;
  const refMs = Date.now();

  const familyMap: Record<string, { onHand: number; allocated: number; qtyAlocavel: number; total: number; ate48h: number; ate1semana: number; acima1semana: number }> = {
    PICSHORT: { onHand: 0, allocated: 0, qtyAlocavel: 0, total: 0, ate48h: 0, ate1semana: 0, acima1semana: 0 },
    SUBIDA: { onHand: 0, allocated: 0, qtyAlocavel: 0, total: 0, ate48h: 0, ate1semana: 0, acima1semana: 0 },
    RUA: { onHand: 0, allocated: 0, qtyAlocavel: 0, total: 0, ate48h: 0, ate1semana: 0, acima1semana: 0 },
  };

  for (const r of records) {
    onHand += r.quantity;
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, refMs);
    if (tier === 'decision_48h') ate48h += r.quantity;
    else if (tier === 'critical_7d') ate1semana += r.quantity;
    else if (tier === 'adjustable_over_7d') acima1semana += r.quantity;

    const fam = (r.family as string) || 'PICSHORT';
    if (!familyMap[fam]) {
      familyMap[fam] = { onHand: 0, allocated: 0, qtyAlocavel: 0, total: 0, ate48h: 0, ate1semana: 0, acima1semana: 0 };
    }
    familyMap[fam].onHand += r.quantity;
    familyMap[fam].qtyAlocavel += r.quantity;
    familyMap[fam].total += r.quantity;
    if (tier === 'decision_48h') familyMap[fam].ate48h += r.quantity;
    else if (tier === 'critical_7d') familyMap[fam].ate1semana += r.quantity;
    else if (tier === 'adjustable_over_7d') familyMap[fam].acima1semana += r.quantity;
  }

  const porFaseSetor: Record<string, HistoricoTotaisFaseSetorItem> = {};
  for (const [k, v] of Object.entries(familyMap)) {
    porFaseSetor[k] = {
      nome: k,
      ...v,
    };
  }

  return {
    id: safeId,
    data,
    nomeAba: 'PICKING',
    abaId: 'inventario',
    panelId: safePanelId,
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    uploadedAtIso: snapshot.extractedAtIso || new Date().toISOString(),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'picking.xlsx', 200),
    fileSize: Number.isFinite(snapshot.workbook.fileSize) && snapshot.workbook.fileSize >= 0 ? snapshot.workbook.fileSize : 0,
    onHand,
    allocated: 0,
    qtyAlocavel: onHand,
    totaisPorPrazo: {
      ate48h,
      ate1semana,
      acima1semana,
      semData: 0,
    },
    porFaseSetor,
  };
}

export function buildHistoricoTotaisForSector(
  sector: 'recebimento' | 'expedicao',
  snapshot: SavedSnapshot,
  panelId: string = DEFAULT_PANEL_ID,
  ownerUid: string = ''
): HistoricoTotaisDoc {
  const ext = extractTransientDataForSnapshot(snapshot);
  const reportDate = getSnapshotReportDateKey(snapshot) || snapshot.extractedDate || getTodayIsoDate();
  const data = getSnapshotCutoffDateKey(snapshot) || reportDate;
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeId = sanitizeFirestoreId(`${sector}_${reportDate}_${snapshot.id}`).slice(0, 128);

  const records = ext?.records || [];
  let onHand = 0;
  let ate48h = 0;
  let ate1semana = 0;
  let acima1semana = 0;
  const refMs = Date.now();

  const groupMap: Record<string, { onHand: number; allocated: number; qtyAlocavel: number; total: number; ate48h: number; ate1semana: number; acima1semana: number }> = {};

  for (const r of records) {
    onHand += r.quantity;
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, refMs);
    if (tier === 'decision_48h') ate48h += r.quantity;
    else if (tier === 'critical_7d') ate1semana += r.quantity;
    else if (tier === 'adjustable_over_7d') acima1semana += r.quantity;

    const grp = (r.normalizedCode || r.rawPosition || r.family || 'SETOR').trim().toUpperCase() || 'SETOR';
    if (!groupMap[grp]) {
      groupMap[grp] = { onHand: 0, allocated: 0, qtyAlocavel: 0, total: 0, ate48h: 0, ate1semana: 0, acima1semana: 0 };
    }
    groupMap[grp].onHand += r.quantity;
    groupMap[grp].qtyAlocavel += r.quantity;
    groupMap[grp].total += r.quantity;
    if (tier === 'decision_48h') groupMap[grp].ate48h += r.quantity;
    else if (tier === 'critical_7d') groupMap[grp].ate1semana += r.quantity;
    else if (tier === 'adjustable_over_7d') groupMap[grp].acima1semana += r.quantity;
  }

  const porFaseSetor: Record<string, HistoricoTotaisFaseSetorItem> = {};
  for (const [k, v] of Object.entries(groupMap)) {
    porFaseSetor[k] = {
      nome: k,
      ...v,
    };
  }

  return {
    id: safeId,
    data,
    nomeAba: sector === 'recebimento' ? 'RECEBIMENTO' : 'EXPEDIÇÃO',
    abaId: sector,
    panelId: safePanelId,
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    uploadedAtIso: snapshot.extractedAtIso || new Date().toISOString(),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, `${sector}.xlsx`, 200),
    fileSize: Number.isFinite(snapshot.workbook.fileSize) && snapshot.workbook.fileSize >= 0 ? snapshot.workbook.fileSize : 0,
    onHand,
    allocated: 0,
    qtyAlocavel: onHand,
    totaisPorPrazo: {
      ate48h,
      ate1semana,
      acima1semana,
      semData: 0,
    },
    porFaseSetor,
  };
}

export async function saveHistoricoTotaisToCloud(docData: HistoricoTotaisDoc): Promise<boolean> {
  if (isFirestoreQuotaExceeded()) return false;
  const path = `historico_totais/${docData.id}`;
  try {
    const docRef = doc(db, 'historico_totais', docData.id);
    const payload = {
      id: docData.id,
      data: docData.data,
      nomeAba: docData.nomeAba,
      abaId: docData.abaId,
      panelId: docData.panelId,
      ownerUid: docData.ownerUid,
      isPublished: true,
      uploadedAtIso: docData.uploadedAtIso,
      fileName: docData.fileName,
      fileSize: docData.fileSize || 0,
      onHand: Number(docData.onHand) || 0,
      allocated: Number(docData.allocated) || 0,
      qtyAlocavel: Number(docData.qtyAlocavel) || 0,
      totaisPorPrazo: docData.totaisPorPrazo || { ate48h: 0, ate1semana: 0, acima1semana: 0, semData: 0 },
      porFaseSetor: docData.porFaseSetor || {},
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    await setDoc(docRef, payload);
    return true;
  } catch (error) {
    if (isQuotaExceededError(error)) {
      markFirestoreQuotaExceeded();
      return false;
    }
    handleFirestoreError(error, OperationType.WRITE, path);
    return false;
  }
}

export async function loadCloudHistoricoTotais(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<HistoricoTotaisDoc[]> {
  if (isFirestoreQuotaExceeded()) return [];
  const colRef = collection(db, 'historico_totais');
  try {
    let snaps;
    if (forceServer) {
      snaps = await getDocsFromServer(colRef);
    } else {
      try {
        snaps = await getDocsFromCache(colRef);
        if (snaps.empty) {
          snaps = await getDocs(colRef);
        }
      } catch {
        snaps = await getDocs(colRef);
      }
    }
    const list: HistoricoTotaisDoc[] = [];
    snaps.forEach((docSnap) => {
      if (docSnap.exists()) {
        const d = docSnap.data() as HistoricoTotaisDoc;
        list.push({ ...d, id: docSnap.id });
      }
    });
    return list.sort((a, b) => {
      const cmp = a.data.localeCompare(b.data);
      if (cmp !== 0) return cmp;
      return (a.uploadedAtIso || '').localeCompare(b.uploadedAtIso || '');
    });
  } catch (error) {
    if (isQuotaExceededError(error)) {
      markFirestoreQuotaExceeded();
      return [];
    }
    try {
      handleFirestoreError(error, OperationType.LIST, 'historico_totais');
    } catch {
      // Avoid propagating uncaught error from historico_totais read
    }
    return [];
  }
}

export function subscribeCloudHistoricoTotais(
  panelId: string = DEFAULT_PANEL_ID,
  onUpdate: (docs: HistoricoTotaisDoc[]) => void,
  onError?: (err: unknown) => void
): Unsubscribe {
  if (isFirestoreQuotaExceeded()) {
    onUpdate([]);
    return () => {};
  }
  const colRef = collection(db, 'historico_totais');
  return onSnapshot(
    colRef,
    (snaps) => {
      const list: HistoricoTotaisDoc[] = [];
      snaps.forEach((docSnap) => {
        if (docSnap.exists()) {
          const d = docSnap.data() as HistoricoTotaisDoc;
          list.push({ ...d, id: docSnap.id });
        }
      });
      list.sort((a, b) => {
        const cmp = a.data.localeCompare(b.data);
        if (cmp !== 0) return cmp;
        return (a.uploadedAtIso || '').localeCompare(b.uploadedAtIso || '');
      });
      onUpdate(list);
    },
    (error) => {
      if (isQuotaExceededError(error)) {
        markFirestoreQuotaExceeded();
      }
      try {
        handleFirestoreError(error, OperationType.LIST, 'historico_totais');
      } catch (wrapped) {
        onError?.(wrapped instanceof Error ? wrapped : new Error(String(error)));
      }
    }
  );
}

export async function deleteHistoricoTotaisFromCloud(id: string): Promise<boolean> {
  if (isFirestoreQuotaExceeded()) return false;
  const path = `historico_totais/${id}`;
  try {
    await deleteDoc(doc(db, 'historico_totais', id));
    return true;
  } catch (error) {
    if (isQuotaExceededError(error)) {
      markFirestoreQuotaExceeded();
      return false;
    }
    handleFirestoreError(error, OperationType.DELETE, path);
    return false;
  }
}

export function historicoTotaisToGeneralStockFile(doc: HistoricoTotaisDoc): GeneralStockFileRecord {
  const cloudBuckets: GeneralStockCloudBucket[] = [];
  const entries = Object.entries(doc.porFaseSetor || {});

  for (const [fase, item] of entries) {
    cloudBuckets.push({
      d: doc.data,
      l: formatIsoDatePtBr(doc.data),
      s: new Date(doc.data).getTime() || 0,
      cd: true,
      p: fase,
      c: fase,
      ql: item.onHand,
      qm: item.allocated,
      n: 1,
    });
  }

  if (cloudBuckets.length === 0) {
    cloudBuckets.push({
      d: doc.data,
      l: formatIsoDatePtBr(doc.data),
      s: new Date(doc.data).getTime() || 0,
      cd: true,
      p: 'Posição de estoque',
      c: 'Posição de estoque',
      ql: doc.onHand,
      qm: doc.allocated,
      n: 1,
    });
  }

  return {
    id: doc.id,
    label: `${doc.fileName} (${formatIsoDatePtBr(doc.data)})`,
    uploadedAtIso: doc.uploadedAtIso,
    detectedDate: doc.data,
    workbook: {
      fileName: doc.fileName,
      fileSize: doc.fileSize || 0,
      extension: 'xlsx',
      loadedAt: doc.uploadedAtIso,
      sheets: [
        {
          name: 'Resumo Consolidado',
          rowCount: cloudBuckets.length,
          colCount: 14,
          rows: [],
          hasDetectedHeader: true,
          isCloudCompact: true,
          detectedMaxCalendarDate: doc.data,
        },
      ],
    },
    selectedSheetIndex: 0,
    cloudBuckets,
    cloudSampleRows: [],
    cloudHeaders: {
      pos: 'FASE',
      colL: 'On Hand',
      colM: 'Allocated',
      colN: 'QTY Alocável',
    },
    isCloudCompact: true,
  };
}

export function historicoTotaisToSorterSnapshot(doc: HistoricoTotaisDoc): SorterSavedSnapshot {
  const cloudBuckets: SorterCloudBucket[] = [];
  const entries = Object.entries(doc.porFaseSetor || {});

  for (const [name, item] of entries) {
    cloudBuckets.push({
      s: name,
      d: doc.data,
      l: formatIsoDatePtBr(doc.data),
      t: new Date(doc.data).getTime() || 0,
      h: false,
      c: true,
      f: item.onHand,
      g: item.allocated,
      n: 1,
      st: name,
    });
  }

  if (cloudBuckets.length === 0) {
    cloudBuckets.push({
      s: 'SORTER GERAL',
      d: doc.data,
      l: formatIsoDatePtBr(doc.data),
      t: new Date(doc.data).getTime() || 0,
      h: false,
      c: true,
      f: doc.onHand,
      g: doc.allocated,
      n: 1,
      st: 'SORTER GERAL',
    });
  }

  return {
    id: doc.id,
    label: `${doc.fileName} (${formatIsoDatePtBr(doc.data)})`,
    extractedDate: doc.data,
    extractedAtIso: doc.uploadedAtIso,
    workbook: {
      fileName: doc.fileName,
      fileSize: doc.fileSize || 0,
      extension: 'xlsx',
      loadedAt: doc.uploadedAtIso,
      sheets: [
        {
          name: 'Resumo Consolidado Sorter',
          rowCount: cloudBuckets.length,
          colCount: 10,
          rows: [],
          hasDetectedHeader: true,
          isCloudCompact: true,
          detectedMaxCalendarDate: doc.data,
        },
      ],
    },
    selectedSheetIndex: 0,
    criteria: {
      colFLetter: 'F',
      colGLetter: 'G',
      colHLetter: 'H',
      dateColLetter: 'J',
      hasHeaderRow: true,
      referenceMode: 'file_max',
    },
    maxFileTimestampMs: new Date(doc.data).getTime() || 0,
    cloudBuckets,
    cloudSampleRows: [],
    cloudHeaders: {
      f: 'On Hand (F)',
      g: 'Allocated (G)',
      h: 'SORTER',
      d: 'DATA',
    },
    isCloudCompact: true,
  };
}

export function historicoTotaisToSavedSnapshot(
  doc: HistoricoTotaisDoc,
  moduleKind: 'picking' | 'recebimento' | 'expedicao' = 'picking'
): SavedSnapshot {
  const entries = Object.entries(doc.porFaseSetor || {});
  const records: CloudCompactRecord[] = [];

  for (const [code, item] of entries) {
    const fam: TransientFamily =
      code === 'SUBIDA' || code === 'RUA' || code === 'PICSHORT'
        ? code
        : 'PICSHORT';

    records.push({
      d: doc.data,
      l: formatIsoDatePtBr(doc.data),
      s: new Date(doc.data).getTime() || 0,
      c: true,
      p: code,
      f: fam,
      q: item.onHand,
      n: 1,
    });
  }

  if (records.length === 0) {
    records.push({
      d: doc.data,
      l: formatIsoDatePtBr(doc.data),
      s: new Date(doc.data).getTime() || 0,
      c: true,
      p: 'PICSHORT',
      f: 'PICSHORT',
      q: doc.onHand,
      n: 1,
    });
  }

  return rehydrateCloudSnapshot({
    id: doc.id,
    panelId: doc.panelId || DEFAULT_PANEL_ID,
    ownerUid: doc.ownerUid || '',
    isPublished: true,
    label: `${doc.fileName} (${formatIsoDatePtBr(doc.data)})`,
    fileName: doc.fileName,
    fileSize: doc.fileSize || 0,
    extension: 'xlsx',
    sheetName: 'Resumo Consolidado',
    hasDetectedHeader: true,
    extractedDate: doc.data,
    extractedAtIso: doc.uploadedAtIso,
    isBaseline: doc.data.endsWith('-11-13'),
    positionColLetter: 'C',
    quantityColLetter: 'L',
    dateColLetter: 'S',
    records,
    sampleRows: [],
  });
}
