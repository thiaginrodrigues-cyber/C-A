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
  getReportDefaultIsoDate,
  normalizeCategoryName,
  normalizeCompactKey,
  normalizePlainText,
} from './generalStockEngine';
import { buildSorterCloudPayloadData } from './sorterEngine';
import {
  deduplicateSnapshotsByFinalDate,
  formatIsoDatePtBr,
  getSnapshotFinalDateKey,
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
    getSnapshotFinalDateKey(snapshot) || snapshot.extractedDate,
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

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: rows.length,
    colCount,
    rows,
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: data.extractedDate || null,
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
    extractedDate: data.extractedDate,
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
        snapshots: deduplicateSnapshotsByFinalDate(latestSnapshots),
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

  const orderedSnapshots = deduplicateSnapshotsByFinalDate(snapshots);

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
      getSnapshotFinalDateKey(snap) || snap.extractedDate,
      getTodayIsoDate(),
      20
    );
    targetIds.add(snapId);
    publishedDatesMap.set(snapId, extractedDate);
    publishedHashesMap.set(snapId, snapHash);
    orderedDateLabels.push(formatIsoDatePtBr(extractedDate).slice(0, 5) || snap.label);

    if (existingIds.has(snapId) && previousHashes?.get(snapId) === snapHash) {
      continue;
    }

    const payload = compactSnapshotForCloud(snap, safePanelId, safeOwnerUid);
    const snapPath = `panels/${safePanelId}/snapshots/${payload.id}`;
    const snapRef = doc(db, 'panels', safePanelId, 'snapshots', payload.id);

    if (existingIds.has(payload.id)) {
      try {
        await updateDoc(snapRef, {
          label: payload.label,
          fileName: payload.fileName,
          fileSize: payload.fileSize,
          extension: payload.extension,
          sheetName: payload.sheetName,
          hasDetectedHeader: payload.hasDetectedHeader,
          extractedDate: payload.extractedDate,
          extractedAtIso: payload.extractedAtIso,
          isBaseline: payload.isBaseline,
          isPublished: true,
          positionColLetter: payload.positionColLetter,
          quantityColLetter: payload.quantityColLetter,
          dateColLetter: payload.dateColLetter,
          records: payload.records,
          sampleRows: payload.sampleRows,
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
    getSnapshotFinalDateKey(s),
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
    extractedDate: nonEmptyTrimmed(snapshot.extractedDate, getTodayIsoDate(), 20),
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
    extractedDate: data.extractedDate,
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

    const payload = compactSorterSnapshotForCloud(snap, safePanelId, safeOwnerUid);
    const snapPath = `panels/${safePanelId}/sorterSnapshots/${payload.id}`;
    const snapRef = doc(db, 'panels', safePanelId, 'sorterSnapshots', payload.id);

    if (existingIds.has(payload.id)) {
      try {
        await updateDoc(snapRef, {
          label: payload.label,
          fileName: payload.fileName,
          fileSize: payload.fileSize,
          extension: payload.extension,
          sheetName: payload.sheetName,
          hasDetectedHeader: payload.hasDetectedHeader,
          extractedDate: payload.extractedDate,
          extractedAtIso: payload.extractedAtIso,
          isPublished: true,
          colFLetter: payload.colFLetter,
          colGLetter: payload.colGLetter,
          colHLetter: payload.colHLetter,
          dateColLetter: payload.dateColLetter,
          colFHeader: payload.colFHeader,
          colGHeader: payload.colGHeader,
          colHHeader: payload.colHHeader,
          dateHeader: payload.dateHeader,
          referenceMode: payload.referenceMode,
          maxFileDateIso: payload.maxFileDateIso,
          buckets: payload.buckets,
          sampleRows: payload.sampleRows,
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
  rules: CloudGeneralStockMappingRule[];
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

export function compactGeneralStockMappingForCloud(
  mapping: GeneralStockMappingConfig,
  panelId: string,
  ownerUid: string
): Omit<CloudGeneralStockMappingDoc, 'createdAt' | 'updatedAt'> {
  const rules: CloudGeneralStockMappingRule[] = mapping.rules
    .slice(0, 5000)
    .map((r) => ({
      v: nonEmptyTrimmed(r.variation, r.normalizedKey || 'POS', 100),
      k: nonEmptyTrimmed(r.normalizedKey, normalizePlainText(r.variation), 100),
      ck: nonEmptyTrimmed(r.compactKey, normalizeCompactKey(r.variation), 100),
      c: nonEmptyTrimmed(r.category, 'Posição de estoque', 40),
      rc: nonEmptyTrimmed(r.rawCategory, r.category, 60),
    }));

  const payload: Omit<CloudGeneralStockMappingDoc, 'createdAt' | 'updatedAt'> = {
    id: 'current',
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    fileName: nonEmptyTrimmed(mapping.fileName, 'de_para.xlsx', 200),
    sheetName: nonEmptyTrimmed(mapping.sheetName, 'ENDEREÇOS', 120),
    uploadedAtIso: nonEmptyTrimmed(mapping.uploadedAtIso, new Date().toISOString(), 50),
    ignoredRowsCount: Number.isFinite(mapping.ignoredRowsCount) && mapping.ignoredRowsCount >= 0
      ? mapping.ignoredRowsCount
      : 0,
    rules,
  };

  try {
    while (JSON.stringify(payload).length > 880_000 && payload.rules.length > 100) {
      payload.rules = payload.rules.slice(0, Math.floor(payload.rules.length * 0.8));
    }
  } catch {
    payload.rules = payload.rules.slice(0, 100);
  }

  return payload;
}

export function rehydrateCloudGeneralStockMapping(
  data: CloudGeneralStockMappingDoc
): GeneralStockMappingConfig {
  const rules: GeneralStockMappingRule[] = [];
  for (const r of data.rules || []) {
    const cat = normalizeCategoryName(r.c);
    if (!cat) continue;
    rules.push({
      variation: r.v,
      normalizedKey: r.k,
      compactKey: r.ck,
      category: cat,
      rawCategory: r.rc || cat,
    });
  }
  return {
    id: data.id || 'current',
    fileName: data.fileName || 'Gestão - Posições Transitórias',
    sheetName: data.sheetName || 'ENDEREÇOS',
    uploadedAtIso: data.uploadedAtIso || new Date().toISOString(),
    rules,
    ignoredRowsCount: data.ignoredRowsCount || 0,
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
    detectedDate: data.detectedDate,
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

  const reportDocs = await readDocsSmart(reportsQuery, reportsPath, forceServer);
  const mappingDocs = await readDocsSmart(mappingsQuery, mappingsPath, forceServer).catch(
    () => null
  );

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

  let mapping: GeneralStockMappingConfig | null = null;
  if (mappingDocs) {
    mappingDocs.forEach((docSnap) => {
      const candidate = rehydrateCloudGeneralStockMapping(
        docSnap.data() as CloudGeneralStockMappingDoc
      );
      if (!mapping || candidate.uploadedAtIso > mapping.uploadedAtIso) {
        mapping = candidate;
      }
    });
  }

  return {
    exists: true,
    isPublished: Boolean(panelData.isPublished),
    ownerUid: panelData.ownerUid || null,
    reports: sortedReports,
    mapping,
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
      let nextMap: GeneralStockMappingConfig | null = null;
      snapList.forEach((docSnap) => {
        const candidate = rehydrateCloudGeneralStockMapping(
          docSnap.data() as CloudGeneralStockMappingDoc
        );
        if (!nextMap || candidate.uploadedAtIso > nextMap.uploadedAtIso) {
          nextMap = candidate;
        }
      });
      latestMapping = nextMap;
      scheduleEmit();
    },
    (err) => {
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

  if (mapping) {
    const mapPayload = compactGeneralStockMappingForCloud(
      mapping,
      safePanelId,
      safeOwnerUid
    );
    const mapRef = doc(db, 'panels', safePanelId, 'generalStockMappings', mapPayload.id);
    const mapPath = `${mappingsPath}/${mapPayload.id}`;
    const mappingUnchanged =
      existingMappingIds.has(mapPayload.id) &&
      Boolean(previousMappingHash) &&
      previousMappingHash === nextMappingHash;

    if (!mappingUnchanged) {
      if (existingMappingIds.has(mapPayload.id)) {
        try {
          await updateDoc(mapRef, {
            fileName: mapPayload.fileName,
            sheetName: mapPayload.sheetName,
            uploadedAtIso: mapPayload.uploadedAtIso,
            ignoredRowsCount: mapPayload.ignoredRowsCount,
            isPublished: true,
            rules: mapPayload.rules,
            updatedAt: serverTimestamp(),
          });
        } catch (error) {
          handleFirestoreError(error, OperationType.UPDATE, mapPath);
        }
      } else {
        try {
          await setDoc(mapRef, {
            ...mapPayload,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        } catch (error) {
          handleFirestoreError(error, OperationType.CREATE, mapPath);
        }
      }
    }
    for (const oldId of existingMappingIds) {
      if (oldId !== mapPayload.id) {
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

    const payload = compactGeneralStockReportForCloud(
      rep,
      mapping,
      safePanelId,
      safeOwnerUid
    );
    const repPath = `${reportsPath}/${payload.id}`;
    const repRef = doc(db, 'panels', safePanelId, 'generalStockReports', payload.id);

    if (existingIds.has(payload.id)) {
      try {
        await updateDoc(repRef, {
          label: payload.label,
          fileName: payload.fileName,
          fileSize: payload.fileSize,
          extension: payload.extension,
          sheetName: payload.sheetName,
          selectedSheetIndex: payload.selectedSheetIndex,
          detectedDate: payload.detectedDate,
          uploadedAtIso: payload.uploadedAtIso,
          isPublished: true,
          colPosHeader: payload.colPosHeader,
          colLHeader: payload.colLHeader,
          colMHeader: payload.colMHeader,
          colNHeader: payload.colNHeader,
          buckets: payload.buckets,
          sampleRows: payload.sampleRows,
          updatedAt: serverTimestamp(),
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.UPDATE, repPath);
      }
    } else {
      try {
        await setDoc(repRef, {
          ...payload,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.CREATE, repPath);
      }
    }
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

