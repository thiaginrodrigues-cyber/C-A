import {
  doc,
  getDoc,
  getDocFromCache,
  getDocFromServer,
  serverTimestamp,
  setDoc,
  type DocumentReference,
  type DocumentSnapshot,
} from 'firebase/firestore';
import {
  db,
  isFirestoreQuotaExceeded,
  isQuotaExceededError,
  markFirestoreQuotaExceeded,
} from '../firebase';
import type {
  CriteriaConfig,
  GeneralStockCloudBucket,
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
  GeneralStockMappingRule,
  ParsedCell,
  ParsedSheetData,
  SavedSnapshot,
  SorterCloudBucket,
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
  deduplicateGeneralStockFilesByReportDate,
  deduplicateSnapshotsByReportDate,
  deduplicateSorterSnapshotsByReportDate,
  detectIsoDateFromFilename,
  formatIsoDatePtBr,
  getGeneralStockReportDateKey,
  getSnapshotCutoffDateKey,
  getSnapshotReportDateKey,
  getSorterReportDateKey,
  getTodayIsoDate,
  isBaseline1311Snapshot,
  sortGeneralStockFilesChronologically,
  sortSnapshotsChronologically,
} from './snapshotStorage';

export const DEFAULT_PANEL_ID = 'principal';
export const DEPARA_DOC_ID = 'depara_mapa';

const MAX_DOC_BYTES = 860_000;
const LOCAL_CACHE_PREFIX = 'transitolog_tab_cache_v3_';
const DEPARA_LOCAL_CACHE_KEY = 'transitolog_depara_cloud_cache_v3';

// Guarantees at most 1 Firestore network read per document per session unless forceServer=true
const sessionReadCache = new Map<string, unknown>();

export function clearSessionReadCache(): void {
  sessionReadCache.clear();
}

export interface CloudCompactRecord {
  d: string; // dateKey (Coluna S)
  l: string; // dateLabel
  s: number; // dateSortValue
  c: boolean; // isCalendarDate
  p: string; // normalizedCode (Local, Coluna C)
  f: TransientFamily;
  q: number; // total quantity (On Hand)
  n: number; // rowCount
  r?: number; // first 1-based Excel row number
  il?: string; // legacy ILPN
  pl?: string; // legacy single PLT
  plts?: Record<string, number>; // ALL distinct PLTs (Coluna P / Parent LPN ID) -> summed quantity
  ilpns?: Record<string, number>; // ALL distinct ILPNs (Coluna E) without PLT (e.g. PICSHORT) -> summed quantity
  pltIlpns?: Record<string, Record<string, number>>; // PLT -> { ILPN (Coluna E) -> summed quantity }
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
}

export interface CloudTabSnapshotsBundleDoc {
  id: string;
  panelId: string;
  tab: 'picking' | 'recebimento' | 'expedicao';
  ownerUid: string;
  isPublished: boolean;
  baselineSnapshotId: string;
  latestSnapshotId: string;
  snapshots: CloudSnapshotDoc[];
}

export interface CloudPanelLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  baselineSnapshotId: string;
  latestSnapshotId: string;
  snapshots: SavedSnapshot[];
}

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
}

export interface CloudTabSorterBundleDoc {
  id: string;
  panelId: string;
  tab: 'sorter';
  ownerUid: string;
  isPublished: boolean;
  snapshots: CloudSorterSnapshotDoc[];
}

export interface CloudSorterLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  snapshots: SorterSavedSnapshot[];
}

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
}

export interface CloudTabGeneralStockBundleDoc {
  id: string;
  panelId: string;
  tab: 'estoque_geral';
  ownerUid: string;
  isPublished: boolean;
  reports: CloudGeneralStockReportDoc[];
}

export interface CloudDeParaDoc {
  id: string;
  isPublished: boolean;
  ownerUid: string;
  fileName: string;
  sheetName: string;
  uploadedAtIso: string;
  ignoredRowsCount: number;
  byCategory?: Record<string, string[]>;
  packedRules?: string[];
  rules?: { v: string; k?: string; ck?: string; c: string; rc?: string }[];
}

export interface CloudGeneralStockLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  reports: GeneralStockFileRecord[];
  mapping: GeneralStockMappingConfig | null;
}

export interface PublishSnapshotsResult {
  publishedDatesMap: Map<string, string>;
  publishedHashesMap: Map<string, string>;
  orderedDateLabels: string[];
}

export function sanitizeFirestoreId(id: string): string {
  const cleaned = id.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 128);
  return cleaned || `id_${Date.now()}`;
}

export const ESTOQUE_GERAL_DOC_ID = 'estoque_geral';
export const PICKING_DOC_ID = 'picking';
export const SORTER_DOC_ID = 'sorter';
export const RECEBIMENTO_DOC_ID = 'recebimento';
export const EXPEDICAO_DOC_ID = 'expedicao';

export function getSorterCloudPanelId(_panelId: string = DEFAULT_PANEL_ID): string {
  return SORTER_DOC_ID;
}

export function getSectorCloudPanelId(
  _panelId: string = DEFAULT_PANEL_ID,
  sector: 'recebimento' | 'expedicao' = 'recebimento'
): string {
  return sector === 'recebimento' ? RECEBIMENTO_DOC_ID : EXPEDICAO_DOC_ID;
}

export function getTabDocIdForSnapshots(panelIdOrTab: string = DEFAULT_PANEL_ID): {
  docId: string;
  tab: 'picking' | 'recebimento' | 'expedicao';
} {
  const clean = sanitizeFirestoreId(panelIdOrTab).toLowerCase();
  if (
    clean === 'recebimento' ||
    clean.includes('recebimento') ||
    clean.endsWith('_recebimento') ||
    clean.endsWith('_tab_recebimento')
  ) {
    return { docId: RECEBIMENTO_DOC_ID, tab: 'recebimento' };
  }
  if (
    clean === 'expedicao' ||
    clean.includes('expedicao') ||
    clean.endsWith('_expedicao') ||
    clean.endsWith('_tab_expedicao')
  ) {
    return { docId: EXPEDICAO_DOC_ID, tab: 'expedicao' };
  }
  return { docId: PICKING_DOC_ID, tab: 'picking' };
}

export function getTabDocIdForSorter(_panelId?: string): string {
  return SORTER_DOC_ID;
}

export function getTabDocIdForGeneralStock(_panelId?: string): string {
  return ESTOQUE_GERAL_DOC_ID;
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
  if (readOnly && panelId === DEFAULT_PANEL_ID) {
    return 'https://ais-pre-e6nhj4kxdsxxndfus2nwm4-232220072253.us-west2.run.app/?modo=leitura';
  }
  if (typeof window === 'undefined') return 'https://ais-pre-e6nhj4kxdsxxndfus2nwm4-232220072253.us-west2.run.app/?modo=leitura';
  let origin = window.location.origin;
  if (origin.includes('ais-dev-')) {
    origin = origin.replace('ais-dev-', 'ais-pre-');
  }
  const url = new URL(origin);
  url.pathname = '/';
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

export async function saveHistoricoTotaisDoc(
  panelId: string,
  tabId: string,
  nomeAba: string,
  reportDate: string,
  fileName: string,
  fileSize: number,
  onHand: number,
  allocated: number,
  qtyAlocavel: number,
  totaisPorPrazo: { ate48h: number; ate1semana: number; acima1semana: number; semData?: number },
  porFaseSetor: Record<string, { nome: string; onHand: number; allocated: number; qtyAlocavel: number; total: number }>,
  ownerUid: string
): Promise<void> {
  if (isFirestoreQuotaExceeded()) return;
  try {
    const docId = sanitizeFirestoreId(`${panelId}_${tabId}_${reportDate}`);
    const ref = doc(db, 'historico_totais', docId);
    const payload = sanitizeFirestorePayload({
      id: docId,
      data: reportDate,
      nomeAba,
      abaId: tabId,
      panelId: sanitizeFirestoreId(panelId),
      ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
      isPublished: true,
      uploadedAtIso: new Date().toISOString(),
      fileName: nonEmptyTrimmed(fileName, 'planilha.xlsx', 200),
      fileSize: Number.isFinite(fileSize) ? fileSize : 0,
      onHand: Number.isFinite(onHand) ? onHand : 0,
      allocated: Number.isFinite(allocated) ? allocated : 0,
      qtyAlocavel: Number.isFinite(qtyAlocavel) ? qtyAlocavel : 0,
      totaisPorPrazo,
      porFaseSetor,
      updatedAt: serverTimestamp(),
      createdAt: serverTimestamp(),
    });
    await setDoc(ref, payload);
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
    }
  }
}

function nonEmptyTrimmed(value: string | undefined | null, fallback: string, maxLen: number): string {
  const cleaned = String(value ?? '').trim();
  return (cleaned || fallback).slice(0, maxLen);
}

function readLocalJson<T>(key: string): T | null {
  if (typeof window === 'undefined' || !window.localStorage) return null;
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return null;
    return JSON.parse(raw) as T;
  } catch {
    return null;
  }
}

function writeLocalJson(key: string, value: unknown): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // localStorage quota exceeded — ignore safely
  }
}

function removeLocalJson(key: string): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.removeItem(key);
  } catch {
    // ignore
  }
}

/**
 * Single-document read helper:
 * - Never throws on quota limit (silently marks quota exceeded and returns null so localStorage cache serves UI).
 * - Makes at most 1 single-document getDoc call.
 */
async function readSingleDocQuietly(
  ref: DocumentReference,
  forceServer = false
): Promise<DocumentSnapshot | null> {
  if (isFirestoreQuotaExceeded()) {
    try {
      return await getDocFromCache(ref);
    } catch {
      return null;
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
      return null;
    }
  }
}

function sanitizeFirestorePayload<T>(obj: T): T {
  if (obj === undefined || obj === null) return '-' as unknown as T;
  if (typeof obj === 'number' || typeof obj === 'boolean') return obj;
  if (typeof obj === 'string') {
    const trimmed = obj.trim();
    return (trimmed === '' ? '-' : trimmed) as unknown as T;
  }
  if (Array.isArray(obj)) {
    return obj.map((item) => sanitizeFirestorePayload(item)) as unknown as T;
  }
  if (typeof obj === 'object') {
    const cleaned: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
      if (v === undefined || v === null) {
        cleaned[k] = '-';
      } else if (typeof v === 'string' && v.trim() === '') {
        cleaned[k] = '-';
      } else {
        cleaned[k] = sanitizeFirestorePayload(v);
      }
    }
    return cleaned as unknown as T;
  }
  return obj;
}

async function writeSingleDocQuietly(
  ref: DocumentReference,
  payload: Record<string, unknown>
): Promise<boolean> {
  if (isFirestoreQuotaExceeded()) {
    return false;
  }
  try {
    const sanitized = sanitizeFirestorePayload(payload) as Record<string, unknown>;
    await setDoc(ref, {
      ...sanitized,
      updatedAt: serverTimestamp(),
    });
    return true;
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
      return false;
    }
    console.warn('Falha ao salvar documento consolidado no Firestore:', err);
    return false;
  }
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

// ============================================================================
// PICKING / RECEBIMENTO / EXPEDIÇÃO (1 único documento por aba)
// ============================================================================

export function computePickingSnapshotHash(s: SavedSnapshot): string {
  const sheet =
    s.workbook.sheets[s.selectedSheetIndex] ||
    s.workbook.sheets[0];
  const sheetName = sheet?.name || '';
  return [
    'plts_ilpns_v3',
    sanitizeFirestoreId(s.id),
    getSnapshotReportDateKey(s),
    sheetName,
    String(sheet?.rowCount ?? 0),
    s.isBaseline ? '1' : '0',
    s.workbook.fileName,
    s.workbook.fileSize,
    s.criteria?.positionColLetter || 'C',
    s.criteria?.quantityColLetter || 'L',
    s.criteria?.dateColLetter || 'S',
  ].join(':');
}

function isValidPltKey(val: string | undefined | null): val is string {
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
}

export function compactSnapshotForCloud(
  snapshot: SavedSnapshot,
  panelId: string,
  ownerUid: string,
  _isLatest: boolean = false
): CloudSnapshotDoc {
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

  // Agrupa 100% das linhas por Local (Coluna C) + Data (Coluna S),
  // acumulando TODOS os PLTs distintos da Coluna P (Parent LPN ID) e todas as ILPNs da Coluna E
  const groupedMap = new Map<
    string,
    {
      d: string;
      l: string;
      s: number;
      c: boolean;
      p: string;
      f: TransientFamily;
      q: number;
      n: number;
      r: number;
      plts: Record<string, number>;
      ilpns: Record<string, number>;
      pltIlpns: Record<string, Record<string, number>>;
    }
  >();

  for (const rec of ext.records) {
    const qty = Number.isFinite(rec.quantity) ? rec.quantity : 0;
    const dateKey = nonEmptyTrimmed(rec.dateKey, 'SEM_DATA', 32);
    const dateLabel = nonEmptyTrimmed(rec.dateLabel, rec.dateKey || 'Sem data', 32);
    const localCode = nonEmptyTrimmed(rec.normalizedCode, rec.family, 48);
    const groupKey = `${localCode}__${dateKey}`;

    let entry = groupedMap.get(groupKey);
    if (!entry) {
      entry = {
        d: dateKey,
        l: dateLabel,
        s: Number.isFinite(rec.dateSortValue) ? rec.dateSortValue : 0,
        c: Boolean(rec.isCalendarDate),
        p: localCode,
        f: rec.family,
        q: 0,
        n: 0,
        r: Number.isFinite(rec.rowNumber) ? rec.rowNumber : 1,
        plts: {},
        ilpns: {},
        pltIlpns: {},
      };
      groupedMap.set(groupKey, entry);
    }

    entry.q += qty;
    entry.n += 1;
    if (Number.isFinite(rec.rowNumber) && rec.rowNumber < entry.r) {
      entry.r = rec.rowNumber;
    }

    const safeIlpn = isValidPltKey(rec.ilpn) ? nonEmptyTrimmed(rec.ilpn, '', 64) : '';

    if (rec.plts && typeof rec.plts === 'object') {
      for (const [rawCode, rawQty] of Object.entries(rec.plts)) {
        if (!isValidPltKey(rawCode)) continue;
        const safeCode = nonEmptyTrimmed(rawCode, '', 64);
        if (!safeCode) continue;
        const pQty = Number.isFinite(rawQty) ? rawQty : 0;
        entry.plts[safeCode] = (entry.plts[safeCode] || 0) + pQty;
      }
    } else if (isValidPltKey(rec.plt)) {
      const safeCode = nonEmptyTrimmed(rec.plt, '', 64);
      if (safeCode) {
        entry.plts[safeCode] = (entry.plts[safeCode] || 0) + qty;
        if (safeIlpn) {
          if (!entry.pltIlpns[safeCode]) entry.pltIlpns[safeCode] = {};
          entry.pltIlpns[safeCode]![safeIlpn] = (entry.pltIlpns[safeCode]![safeIlpn] || 0) + qty;
        }
      }
    } else if (safeIlpn) {
      entry.ilpns[safeIlpn] = (entry.ilpns[safeIlpn] || 0) + qty;
    }
  }

  const records: CloudCompactRecord[] = Array.from(groupedMap.values()).map((entry) => {
    const compactRec: CloudCompactRecord = {
      d: entry.d,
      l: entry.l,
      s: entry.s,
      c: entry.c,
      p: entry.p,
      f: entry.f,
      q: entry.q,
      n: entry.n,
      r: entry.r,
    };
    if (Object.keys(entry.plts).length > 0) {
      compactRec.plts = entry.plts;
    }
    if (Object.keys(entry.ilpns).length > 0) {
      compactRec.ilpns = entry.ilpns;
    }
    if (Object.keys(entry.pltIlpns).length > 0) {
      compactRec.pltIlpns = entry.pltIlpns;
    }
    return compactRec;
  });

  const rawFileSize = Number(snapshot.workbook.fileSize);
  return {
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
  };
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

  const headerRow: ParsedCell[] = Array.from({ length: colCount }, () => emptyCell());
  headerRow[0] = textCell('ID_REGISTRO');
  headerRow[1] = textCell('DEPOSITO');
  headerRow[posIdx] = textCell('POSICAO');
  headerRow[qtyIdx] = textCell('QUANTIDADE');
  headerRow[dateIdx] = textCell('DATA_SALDO');
  headerRow[4] = textCell('ILPN');
  headerRow[15] = textCell('Parent LPN ID');

  const rows: ParsedCell[][] = [headerRow];

  const isSectorAllPositions =
    data.panelId.endsWith('_recebimento') ||
    data.panelId.endsWith('_expedicao') ||
    data.panelId.endsWith('_tab_recebimento') ||
    data.panelId.endsWith('_tab_expedicao');

  const isSorterMode =
    !isSectorAllPositions &&
    (data.panelId.endsWith('_sorter') ||
      (data.records || []).some((r) => r.f === 'SORTER' || r.p === 'COLUNA C VAZIA'));

  const buildRow = (
    rec: CloudCompactRecord,
    qtyValue: number,
    pltCode?: string,
    ilpnCode?: string
  ): ParsedCell[] => {
    const row: ParsedCell[] = Array.from({ length: colCount }, () => emptyCell());
    row[posIdx] = isSorterMode ? emptyCell() : textCell(rec.p);
    row[qtyIdx] = numCell(Number.isFinite(qtyValue) ? qtyValue : 0);
    if (rec.d !== 'SEM_DATA') {
      const normalizedDateText =
        rec.c && /^\d{4}-\d{2}-\d{2}$/.test(rec.d) ? formatIsoDatePtBr(rec.d) : rec.l;
      if (normalizedDateText) {
        row[dateIdx] = textCell(normalizedDateText);
      }
    }
    if (ilpnCode) {
      row[4] = textCell(ilpnCode);
    }
    if (pltCode) {
      row[15] = textCell(pltCode);
    }
    return row;
  };

  for (const rec of data.records || []) {
    const totalQty = Number.isFinite(rec.q) ? rec.q : 0;
    if (totalQty < 0) continue;

    const pltEntries =
      rec.plts && typeof rec.plts === 'object'
        ? Object.entries(rec.plts).filter(([code]) => isValidPltKey(code))
        : [];
    const directIlpnEntries =
      rec.ilpns && typeof rec.ilpns === 'object'
        ? Object.entries(rec.ilpns).filter(([code]) => isValidPltKey(code))
        : [];

    if (pltEntries.length > 0 || directIlpnEntries.length > 0) {
      let emittedSum = 0;

      for (const [pltCode, pltQtyRaw] of pltEntries) {
        const pltQty = Number.isFinite(pltQtyRaw) ? pltQtyRaw : 0;
        if (pltQty < 0) continue;
        const cleanPlt = pltCode.trim();
        const childIlpnMap = rec.pltIlpns?.[pltCode] || rec.pltIlpns?.[cleanPlt];
        const childEntries =
          childIlpnMap && typeof childIlpnMap === 'object'
            ? Object.entries(childIlpnMap).filter(([code]) => isValidPltKey(code))
            : [];

        if (childEntries.length > 0) {
          let childSum = 0;
          for (const [ilpnCode, ilpnQtyRaw] of childEntries) {
            const ilpnQty = Number.isFinite(ilpnQtyRaw) ? ilpnQtyRaw : 0;
            if (ilpnQty < 0) continue;
            childSum += ilpnQty;
            emittedSum += ilpnQty;
            rows.push(buildRow(rec, ilpnQty, cleanPlt, ilpnCode.trim()));
          }
          const pltRemainder = pltQty - childSum;
          if (pltRemainder > 1e-6) {
            emittedSum += pltRemainder;
            rows.push(buildRow(rec, Number(pltRemainder.toFixed(6)), cleanPlt));
          }
        } else {
          emittedSum += pltQty;
          rows.push(buildRow(rec, pltQty, cleanPlt));
        }
      }

      for (const [ilpnCode, ilpnQtyRaw] of directIlpnEntries) {
        const ilpnQty = Number.isFinite(ilpnQtyRaw) ? ilpnQtyRaw : 0;
        if (ilpnQty < 0) continue;
        emittedSum += ilpnQty;
        rows.push(buildRow(rec, ilpnQty, undefined, ilpnCode.trim()));
      }

      const remainder = totalQty - emittedSum;
      if (remainder > 1e-6) {
        rows.push(buildRow(rec, Number(remainder.toFixed(6))));
      }
    } else {
      rows.push(
        buildRow(
          rec,
          totalQty,
          isValidPltKey(rec.pl) ? rec.pl.trim() : undefined,
          rec.il || undefined
        )
      );
    }
  }

  let trueMaxCalendarDate: string | null = null;
  for (const rec of data.records || []) {
    if (rec.c && /^\d{4}-\d{2}-\d{2}$/.test(rec.d)) {
      if (trueMaxCalendarDate === null || rec.d > trueMaxCalendarDate) {
        trueMaxCalendarDate = rec.d;
      }
    }
  }

  // Always preserve Data do Relatório from filename first, then stored extractedDate (never shift by D-1)
  const resolvedReportDate =
    detectIsoDateFromFilename(data.fileName) ||
    detectIsoDateFromFilename(data.label) ||
    (data.extractedDate && /^\d{4}-\d{2}-\d{2}$/.test(data.extractedDate)
      ? data.extractedDate
      : null) ||
    trueMaxCalendarDate ||
    getTodayIsoDate();

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: rows.length,
    colCount,
    rows,
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: trueMaxCalendarDate || resolvedReportDate,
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

export function hydrateSnapshotsBundle(bundle: CloudTabSnapshotsBundleDoc | null): CloudPanelLoadResult {
  if (!bundle || !Array.isArray(bundle.snapshots)) {
    return {
      exists: false,
      isPublished: false,
      ownerUid: null,
      baselineSnapshotId: '',
      latestSnapshotId: '',
      snapshots: [],
    };
  }
  const rehydrated = bundle.snapshots.map((item) => rehydrateCloudSnapshot(item));
  const deduped = deduplicateSnapshotsByReportDate(rehydrated);
  return {
    exists: true,
    isPublished: Boolean(bundle.isPublished ?? true),
    ownerUid: bundle.ownerUid || null,
    baselineSnapshotId: bundle.baselineSnapshotId || '',
    latestSnapshotId: bundle.latestSnapshotId || '',
    snapshots: sortSnapshotsChronologically(deduped),
  };
}

function stripIlpnsFromSnapshot(snap: CloudSnapshotDoc): CloudSnapshotDoc {
  return {
    ...snap,
    records: snap.records.map(({ ilpns: _ilpns, pltIlpns: _pltIlpns, il: _il, ...rest }) => rest),
  };
}

function stripPltsFromSnapshot(snap: CloudSnapshotDoc): CloudSnapshotDoc {
  return {
    ...snap,
    records: snap.records.map(
      ({ plts: _plts, ilpns: _ilpns, pltIlpns: _pltIlpns, pl: _pl, il: _il, ...rest }) => rest
    ),
  };
}

function compactSnapshotByFamily(
  snap: CloudSnapshotDoc,
  preservePlts: boolean
): CloudSnapshotDoc {
  const famMap = new Map<string, CloudCompactRecord>();
  for (const r of snap.records) {
    const k = `${r.d}__${r.f}`;
    const ex = famMap.get(k);
    if (ex) {
      ex.q += r.q;
      ex.n += r.n;
      if (preservePlts) {
        if (!ex.plts) ex.plts = {};
        if (r.plts) {
          for (const [code, pQty] of Object.entries(r.plts)) {
            if (!isValidPltKey(code)) continue;
            ex.plts[code] = (ex.plts[code] || 0) + pQty;
          }
        } else if (isValidPltKey(r.pl)) {
          ex.plts[r.pl] = (ex.plts[r.pl] || 0) + r.q;
        }
      }
    } else {
      const { plts, pl, il: _il, ilpns: _ilpns, pltIlpns: _pltIlpns, ...base } = r;
      const nextRec: CloudCompactRecord = { ...base, p: r.f };
      if (preservePlts) {
        const mergedPlts: Record<string, number> = {};
        if (plts) {
          for (const [code, pQty] of Object.entries(plts)) {
            if (!isValidPltKey(code)) continue;
            mergedPlts[code] = (mergedPlts[code] || 0) + pQty;
          }
        } else if (isValidPltKey(pl)) {
          mergedPlts[pl] = r.q;
        }
        if (Object.keys(mergedPlts).length > 0) {
          nextRec.plts = mergedPlts;
        }
      }
      famMap.set(k, nextRec);
    }
  }
  return { ...snap, records: Array.from(famMap.values()) };
}

function fitSnapshotsBundleUnderLimit(
  bundle: CloudTabSnapshotsBundleDoc
): CloudTabSnapshotsBundleDoc {
  const fits = (candidate: CloudTabSnapshotsBundleDoc) => {
    try {
      return JSON.stringify(candidate).length <= MAX_DOC_BYTES;
    } catch {
      return false;
    }
  };
  if (fits(bundle)) return bundle;

  // Step 0.5: Drop ILPN detail ONLY from non-latest snapshots (keep latest 100% intact with PLTs + ILPNs)
  const latestIdx = bundle.snapshots.length - 1;
  const keepLatestIlpnsOnly = bundle.snapshots.map((snap, idx) =>
    idx === latestIdx ? snap : stripIlpnsFromSnapshot(snap)
  );
  const step0Bundle: CloudTabSnapshotsBundleDoc = { ...bundle, snapshots: keepLatestIlpnsOnly };
  if (fits(step0Bundle)) return step0Bundle;

  // Step 1: Drop PLT breakdown ONLY from non-latest snapshots (keep 100% of PLTs + ILPNs on the latest snapshot)
  const keepLatestPltsOnly = keepLatestIlpnsOnly.map((snap, idx) =>
    idx === latestIdx ? snap : stripPltsFromSnapshot(snap)
  );
  const step1Bundle: CloudTabSnapshotsBundleDoc = { ...bundle, snapshots: keepLatestPltsOnly };
  if (fits(step1Bundle)) return step1Bundle;

  // Step 2: Compact older non-baseline/non-latest snapshots by (dateKey, family), keeping latest 100% intact
  const compactedMiddle = keepLatestPltsOnly.map((snap, idx) => {
    const isFirst = idx === 0 || snap.isBaseline;
    const isLast = idx === latestIdx;
    if (isFirst || isLast) return snap;
    return compactSnapshotByFamily(snap, false);
  });
  const step2Bundle: CloudTabSnapshotsBundleDoc = { ...bundle, snapshots: compactedMiddle };
  if (fits(step2Bundle)) return step2Bundle;

  // Step 3: Preserve baseline + most recent daily snapshots (always keeping latest with 100% of its PLTs + ILPNs)
  const baseIdx = compactedMiddle.findIndex((s) => s.isBaseline);
  const baseItem = baseIdx >= 0 ? compactedMiddle[baseIdx] : null;
  const others = compactedMiddle.filter((_, i) => i !== baseIdx);
  while (others.length > 1) {
    const candidate: CloudTabSnapshotsBundleDoc = {
      ...bundle,
      snapshots: baseItem ? [baseItem, ...others] : [...others],
    };
    if (fits(candidate)) return candidate;
    others.shift();
  }

  const trimmedBundle: CloudTabSnapshotsBundleDoc = {
    ...bundle,
    snapshots: baseItem ? [baseItem, ...others] : [...others],
  };
  if (fits(trimmedBundle)) return trimmedBundle;

  // Step 3.5: If latest snapshot alone still exceeds 860 KB, drop pltIlpns on latest while keeping ALL PLTs and direct PICSHORT ILPNs
  const latestWithoutPltIlpns = trimmedBundle.snapshots.map((snap, idx) => {
    if (idx !== trimmedBundle.snapshots.length - 1) return snap;
    return {
      ...snap,
      records: snap.records.map(({ pltIlpns: _pltIlpns, ...rest }) => rest),
    };
  });
  const step35Bundle: CloudTabSnapshotsBundleDoc = { ...bundle, snapshots: latestWithoutPltIlpns };
  if (fits(step35Bundle)) return step35Bundle;

  // Step 4: Last-resort family compaction while STILL merging all PLTs on the latest snapshot
  const mergedLatest = latestWithoutPltIlpns.map((snap, idx) =>
    idx === latestWithoutPltIlpns.length - 1
      ? compactSnapshotByFamily(snap, true)
      : compactSnapshotByFamily(snap, false)
  );
  return {
    ...bundle,
    snapshots: mergedLatest,
  };
}

export function readCachedCloudPanelSnapshots(
  panelId: string = DEFAULT_PANEL_ID
): CloudPanelLoadResult | null {
  const { docId } = getTabDocIdForSnapshots(panelId);
  const cached = readLocalJson<CloudTabSnapshotsBundleDoc>(`${LOCAL_CACHE_PREFIX}${docId}`);
  if (!cached) return null;
  return hydrateSnapshotsBundle(cached);
}

export async function loadCloudPanelSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudPanelLoadResult> {
  const { docId } = getTabDocIdForSnapshots(panelId);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  if (!forceServer && sessionReadCache.has(docId)) {
    return sessionReadCache.get(docId) as CloudPanelLoadResult;
  }

  const ref = doc(db, 'panels', docId);
  const snap = await readSingleDocQuietly(ref, forceServer);

  if (snap && snap.exists()) {
    const raw = snap.data() as CloudTabSnapshotsBundleDoc;
    writeLocalJson(cacheKey, raw);
    const hydrated = hydrateSnapshotsBundle(raw);
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const localCached = readLocalJson<CloudTabSnapshotsBundleDoc>(cacheKey);
  if (localCached) {
    const hydrated = hydrateSnapshotsBundle(localCached);
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const empty: CloudPanelLoadResult = {
    exists: false,
    isPublished: false,
    ownerUid: null,
    baselineSnapshotId: '',
    latestSnapshotId: '',
    snapshots: [],
  };
  sessionReadCache.set(docId, empty);
  return empty;
}

export async function publishSnapshotsToCloud(
  panelId: string,
  snapshots: SavedSnapshot[],
  ownerUid: string,
  baselineSnapshotId: string,
  latestSnapshotId: string
): Promise<PublishSnapshotsResult> {
  const { docId, tab } = getTabDocIdForSnapshots(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  const orderedSnapshots = deduplicateSnapshotsByReportDate(snapshots);
  const effectiveBaselineId = sanitizeFirestoreId(
    baselineSnapshotId || orderedSnapshots[0]?.id || ''
  );
  const effectiveLatestId = sanitizeFirestoreId(
    latestSnapshotId || orderedSnapshots[orderedSnapshots.length - 1]?.id || ''
  );

  const publishedDatesMap = new Map<string, string>();
  const publishedHashesMap = new Map<string, string>();
  const orderedDateLabels: string[] = [];
  const compactItems: CloudSnapshotDoc[] = [];

  for (let i = 0; i < orderedSnapshots.length; i++) {
    const snap = orderedSnapshots[i]!;
    const snapId = sanitizeFirestoreId(snap.id);
    const snapHash = computePickingSnapshotHash(snap);
    const reportDate = nonEmptyTrimmed(
      getSnapshotReportDateKey(snap) || snap.extractedDate,
      getTodayIsoDate(),
      20
    );
    const cutoffDate = getSnapshotCutoffDateKey(snap);
    publishedDatesMap.set(snapId, reportDate);
    publishedHashesMap.set(snapId, snapHash);
    orderedDateLabels.push(formatIsoDatePtBr(cutoffDate).slice(0, 5) || snap.label);
    const isLatest = i === orderedSnapshots.length - 1;
    compactItems.push(compactSnapshotForCloud(snap, safePanelId, safeOwnerUid, isLatest));
  }

  const bundle = fitSnapshotsBundleUnderLimit({
    id: docId,
    panelId: safePanelId,
    tab,
    ownerUid: safeOwnerUid,
    isPublished: true,
    baselineSnapshotId: effectiveBaselineId,
    latestSnapshotId: effectiveLatestId,
    snapshots: compactItems,
  });

  // Always update localStorage cache immediately so next open is instant
  writeLocalJson(cacheKey, bundle);
  sessionReadCache.set(docId, hydrateSnapshotsBundle(bundle));

  // Single-document write (1 write total for the entire tab)
  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(ref, bundle as unknown as Record<string, unknown>);

  return { publishedDatesMap, publishedHashesMap, orderedDateLabels };
}

export async function clearCloudPanelSnapshots(panelId: string): Promise<void> {
  const { docId, tab } = getTabDocIdForSnapshots(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  removeLocalJson(cacheKey);
  const emptyBundle: CloudTabSnapshotsBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab,
    ownerUid: 'panel_admin',
    isPublished: true,
    baselineSnapshotId: '',
    latestSnapshotId: '',
    snapshots: [],
  };
  sessionReadCache.set(docId, hydrateSnapshotsBundle(emptyBundle));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(ref, emptyBundle as unknown as Record<string, unknown>);
}

// ============================================================================
// SORTER (1 único documento para a aba Sorter)
// ============================================================================

export function computeSorterSnapshotHash(s: SorterSavedSnapshot): string {
  const sheetName =
    s.workbook.sheets[s.selectedSheetIndex]?.name ||
    s.workbook.sheets[0]?.name ||
    '';
  const cloudBuckets = s.cloudBuckets || [];
  const hasCde =
    !s.isCloudCompact ||
    cloudBuckets.length === 0 ||
    cloudBuckets.some(
      (b) => b.st !== undefined || b.es !== undefined || b.v !== undefined
    );
  return [
    sanitizeFirestoreId(s.id),
    getSorterReportDateKey(s),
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
): CloudSorterSnapshotDoc {
  const sheet =
    snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
    snapshot.workbook.sheets[0];

  const { buckets, headers, maxFileTimestampMs } = buildSorterCloudPayloadData(snapshot);
  const rawFileSize = Number(snapshot.workbook.fileSize);

  // Salva apenas o resumo agrupado por data/sorter (nunca sampleRows / linhas brutas)
  return {
    id: sanitizeFirestoreId(snapshot.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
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
  };
}

export function rehydrateCloudSorterSnapshot(
  data: CloudSorterSnapshotDoc
): SorterSavedSnapshot {
  const maxFileTimestampMs = data.maxFileDateIso ? Date.parse(data.maxFileDateIso) : null;

  const criteria: SorterCriteriaConfig = {
    colFLetter: data.colFLetter || 'F',
    colGLetter: data.colGLetter || 'G',
    colHLetter: data.colHLetter || 'H',
    dateColLetter: data.dateColLetter || '',
    hasHeaderRow: Boolean(data.hasDetectedHeader),
    referenceMode: data.referenceMode === 'file_max' ? 'file_max' : 'now',
  };

  const resolvedDate =
    detectIsoDateFromFilename(data.fileName) ||
    detectIsoDateFromFilename(data.label) ||
    (data.extractedDate && /^\d{4}-\d{2}-\d{2}$/.test(data.extractedDate)
      ? data.extractedDate
      : null) ||
    getTodayIsoDate();

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: (data.buckets || []).length,
    colCount: 19,
    rows: [],
    hasDetectedHeader: Boolean(data.hasDetectedHeader),
    isCloudCompact: true,
    detectedMaxCalendarDate: resolvedDate,
  };

  return {
    id: data.id,
    label: data.label,
    extractedDate: resolvedDate,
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
      maxFileTimestampMs && Number.isFinite(maxFileTimestampMs) ? maxFileTimestampMs : null,
    cloudBuckets: data.buckets || [],
    cloudSampleRows: [],
    cloudHeaders: {
      f: data.colFHeader || `Coluna ${criteria.colFLetter}`,
      g: data.colGHeader || `Coluna ${criteria.colGLetter}`,
      h: data.colHHeader || `Coluna ${criteria.colHLetter}`,
      d: data.dateHeader || (criteria.dateColLetter ? `Coluna ${criteria.dateColLetter}` : 'Sem data'),
    },
    isCloudCompact: true,
  };
}

export function hydrateSorterBundle(bundle: CloudTabSorterBundleDoc | null): CloudSorterLoadResult {
  if (!bundle || !Array.isArray(bundle.snapshots)) {
    return { exists: false, isPublished: false, ownerUid: null, snapshots: [] };
  }
  const rehydrated = bundle.snapshots.map((item) => rehydrateCloudSorterSnapshot(item));
  const deduped = deduplicateSorterSnapshotsByReportDate(rehydrated);
  return {
    exists: true,
    isPublished: Boolean(bundle.isPublished ?? true),
    ownerUid: bundle.ownerUid || null,
    snapshots: deduped,
  };
}

function fitSorterBundleUnderLimit(
  bundle: CloudTabSorterBundleDoc
): CloudTabSorterBundleDoc {
  const fits = (candidate: CloudTabSorterBundleDoc) => {
    try {
      return JSON.stringify(candidate).length <= MAX_DOC_BYTES;
    } catch {
      return false;
    }
  };
  if (fits(bundle)) return bundle;

  // Compact buckets by (sorter, dateKey) keeping setor/es/v
  const compacted = bundle.snapshots.map((snap) => {
    const map = new Map<string, SorterCloudBucket>();
    for (const b of snap.buckets) {
      const k = `${b.s}__${b.d}__${b.st || ''}`;
      const ex = map.get(k);
      if (ex) {
        ex.f += b.f;
        ex.g += b.g;
        ex.n += b.n;
      } else {
        map.set(k, { ...b });
      }
    }
    return { ...snap, buckets: Array.from(map.values()) };
  });

  const next: CloudTabSorterBundleDoc = { ...bundle, snapshots: compacted };
  if (fits(next)) return next;

  const trimmed = [...compacted];
  while (trimmed.length > 1) {
    const candidate: CloudTabSorterBundleDoc = { ...bundle, snapshots: trimmed };
    if (fits(candidate)) return candidate;
    trimmed.shift();
  }
  return { ...bundle, snapshots: trimmed };
}

export function readCachedCloudSorterSnapshots(
  panelId: string = DEFAULT_PANEL_ID
): CloudSorterLoadResult | null {
  const docId = getTabDocIdForSorter(panelId);
  const cached = readLocalJson<CloudTabSorterBundleDoc>(`${LOCAL_CACHE_PREFIX}${docId}`);
  if (!cached) return null;
  return hydrateSorterBundle(cached);
}

export async function loadCloudSorterSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudSorterLoadResult> {
  const docId = getTabDocIdForSorter(panelId);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  if (!forceServer && sessionReadCache.has(docId)) {
    return sessionReadCache.get(docId) as CloudSorterLoadResult;
  }

  const ref = doc(db, 'panels', docId);
  const snap = await readSingleDocQuietly(ref, forceServer);

  if (snap && snap.exists()) {
    const raw = snap.data() as CloudTabSorterBundleDoc;
    writeLocalJson(cacheKey, raw);
    const hydrated = hydrateSorterBundle(raw);
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const localCached = readLocalJson<CloudTabSorterBundleDoc>(cacheKey);
  if (localCached) {
    const hydrated = hydrateSorterBundle(localCached);
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const empty: CloudSorterLoadResult = {
    exists: false,
    isPublished: false,
    ownerUid: null,
    snapshots: [],
  };
  sessionReadCache.set(docId, empty);
  return empty;
}

export async function publishSorterSnapshotsToCloud(
  panelId: string,
  snapshots: SorterSavedSnapshot[],
  ownerUid: string
): Promise<Map<string, string>> {
  const docId = getTabDocIdForSorter(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  const ordered = deduplicateSorterSnapshotsByReportDate(snapshots);
  const publishedHashes = new Map<string, string>();
  const compactItems: CloudSorterSnapshotDoc[] = [];

  for (const snap of ordered) {
    const snapId = sanitizeFirestoreId(snap.id);
    publishedHashes.set(snapId, computeSorterSnapshotHash(snap));
    compactItems.push(compactSorterSnapshotForCloud(snap, safePanelId, safeOwnerUid));
  }

  const bundle = fitSorterBundleUnderLimit({
    id: docId,
    panelId: safePanelId,
    tab: 'sorter',
    ownerUid: safeOwnerUid,
    isPublished: true,
    snapshots: compactItems,
  });

  writeLocalJson(cacheKey, bundle);
  sessionReadCache.set(docId, hydrateSorterBundle(bundle));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(ref, bundle as unknown as Record<string, unknown>);

  return publishedHashes;
}

export async function clearCloudSorterSnapshots(panelId: string): Promise<void> {
  const docId = getTabDocIdForSorter(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  removeLocalJson(cacheKey);
  const emptyBundle: CloudTabSorterBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab: 'sorter',
    ownerUid: 'panel_admin',
    isPublished: true,
    snapshots: [],
  };
  sessionReadCache.set(docId, hydrateSorterBundle(emptyBundle));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(ref, emptyBundle as unknown as Record<string, unknown>);
}

// ============================================================================
// DE/PARA (1 único documento JSON em panels/depara_mapa)
// ============================================================================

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

function compactDeParaForSingleDoc(
  mapping: GeneralStockMappingConfig,
  ownerUid: string
): CloudDeParaDoc {
  const byCategory: Record<string, string[]> = {};
  const seenPerCat = new Map<string, Set<string>>();
  let approxBytes = 512;

  for (const r of mapping.rules) {
    const variation = nonEmptyTrimmed(r.variation, r.normalizedKey || 'POS', 100);
    const category = nonEmptyTrimmed(r.category, 'Posição de estoque', 40);
    let seen = seenPerCat.get(category);
    if (!seen) {
      seen = new Set<string>();
      seenPerCat.set(category, seen);
      byCategory[category] = [];
      approxBytes += category.length + 12;
    }
    if (seen.has(variation)) continue;
    const nextBytes = approxBytes + variation.length + 4;
    if (nextBytes > MAX_DOC_BYTES) break;
    seen.add(variation);
    byCategory[category]!.push(variation);
    approxBytes = nextBytes;
  }

  return {
    id: DEPARA_DOC_ID,
    isPublished: true,
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
    fileName: nonEmptyTrimmed(mapping.fileName, 'de_para.xlsx', 200),
    sheetName: nonEmptyTrimmed(mapping.sheetName, 'ENDEREÇOS', 120),
    uploadedAtIso: nonEmptyTrimmed(mapping.uploadedAtIso, new Date().toISOString(), 50),
    ignoredRowsCount:
      Number.isFinite(mapping.ignoredRowsCount) && mapping.ignoredRowsCount >= 0
        ? mapping.ignoredRowsCount
        : 0,
    byCategory,
  };
}

export function rehydrateDeParaDoc(data: CloudDeParaDoc | null): GeneralStockMappingConfig | null {
  if (!data) return null;
  const rules: GeneralStockMappingRule[] = [];

  if (data.byCategory && typeof data.byCategory === 'object') {
    for (const [rawCat, variations] of Object.entries(data.byCategory)) {
      const cat = normalizeCategoryName(rawCat);
      if (!cat || !Array.isArray(variations)) continue;
      for (const variation of variations) {
        if (typeof variation !== 'string' || !variation.trim()) continue;
        const norm = normalizePlainText(variation);
        const compact = normalizeCompactKey(variation);
        const isImported =
          norm === 'IMPORTED' ||
          compact === 'IMPORTED' ||
          norm === 'IMPORTADO' ||
          compact === 'IMPORTADO' ||
          /^IMPORTED(?:[\s\-_].*)?$/.test(norm);
        const finalCat = isImported ? ('Importado' as const) : cat;
        rules.push({
          variation,
          normalizedKey: norm,
          compactKey: compact,
          category: finalCat,
          rawCategory: isImported ? 'Importado' : rawCat || cat,
        });
      }
    }
  } else if (Array.isArray(data.packedRules)) {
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
  } else if (Array.isArray(data.rules)) {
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

  if (rules.length === 0) return null;

  return {
    id: DEPARA_DOC_ID,
    fileName: data.fileName || 'Gestão - Posições Transitórias',
    sheetName: data.sheetName || 'ENDEREÇOS',
    uploadedAtIso: data.uploadedAtIso || new Date().toISOString(),
    rules,
    ignoredRowsCount: data.ignoredRowsCount || 0,
  };
}

export function readCachedDeParaMapping(): GeneralStockMappingConfig | null {
  const cached = readLocalJson<CloudDeParaDoc>(DEPARA_LOCAL_CACHE_KEY);
  return rehydrateDeParaDoc(cached);
}

export async function loadCloudDeParaMapping(
  forceServer = false
): Promise<GeneralStockMappingConfig | null> {
  if (!forceServer && sessionReadCache.has(DEPARA_DOC_ID)) {
    return (sessionReadCache.get(DEPARA_DOC_ID) as GeneralStockMappingConfig | null) ?? null;
  }

  const ref = doc(db, 'panels', DEPARA_DOC_ID);
  const snap = await readSingleDocQuietly(ref, forceServer);
  if (snap && snap.exists()) {
    const raw = snap.data() as CloudDeParaDoc;
    writeLocalJson(DEPARA_LOCAL_CACHE_KEY, raw);
    const hydrated = rehydrateDeParaDoc(raw);
    sessionReadCache.set(DEPARA_DOC_ID, hydrated);
    return hydrated;
  }

  const localCached = readCachedDeParaMapping();
  sessionReadCache.set(DEPARA_DOC_ID, localCached);
  return localCached;
}

export async function saveCloudDeParaMapping(
  mapping: GeneralStockMappingConfig,
  ownerUid: string
): Promise<boolean> {
  const payload = compactDeParaForSingleDoc(mapping, ownerUid);
  writeLocalJson(DEPARA_LOCAL_CACHE_KEY, payload);
  sessionReadCache.set(DEPARA_DOC_ID, rehydrateDeParaDoc(payload));

  const ref = doc(db, 'panels', DEPARA_DOC_ID);
  return writeSingleDocQuietly(ref, payload as unknown as Record<string, unknown>);
}

// ============================================================================
// ESTOQUE GERAL (1 único documento para a aba + 1 único documento panels/depara_mapa)
// ============================================================================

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
    getGeneralStockReportDateKey(report),
    sheetName,
    report.selectedSheetIndex,
    report.workbook.fileName,
    report.workbook.fileSize,
    computeGeneralStockMappingHash(mapping),
  ].join(':');
}

function aggregateGeneralBucketsByDateAndCategory(
  buckets: GeneralStockCloudBucket[]
): GeneralStockCloudBucket[] {
  // Agrupa exclusivamente por (Data da Coluna S, FASE) — zero linhas brutas do Excel
  const grouped = new Map<string, GeneralStockCloudBucket>();
  for (const b of buckets) {
    const cat = (b.c || '').trim();
    const posLabel =
      cat === 'Sem Endereço'
        ? '(Coluna C vazia)'
        : cat === 'Importado'
          ? 'Importado'
          : cat || b.p.slice(0, 48);
    const key = cat ? `${b.d}__CAT__${cat}` : `${b.d}__UNMAPPED__${b.p.slice(0, 48)}`;
    const existing = grouped.get(key);
    if (existing) {
      existing.ql += b.ql;
      existing.qm += b.qm;
      existing.n += b.n;
    } else {
      grouped.set(key, {
        d: b.d,
        l: b.l,
        s: b.s,
        cd: b.cd,
        p: posLabel,
        c: cat,
        ql: b.ql,
        qm: b.qm,
        n: b.n,
      });
    }
  }
  return Array.from(grouped.values());
}

export function compactGeneralStockReportForCloud(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  panelId: string,
  ownerUid: string
): CloudGeneralStockReportDoc {
  const sheet =
    report.workbook.sheets[report.selectedSheetIndex] || report.workbook.sheets[0];

  const { headers, buckets } = buildGeneralStockCloudPayloadData(report, mapping);
  const summaryBuckets = aggregateGeneralBucketsByDateAndCategory(buckets);

  const rawFileSize = Number(report.workbook.fileSize);
  const detectedDate = nonEmptyTrimmed(
    getGeneralStockReportDateKey(report) || getReportDefaultIsoDate(report),
    getTodayIsoDate(),
    20
  );

  return {
    id: sanitizeFirestoreId(report.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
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
    buckets: summaryBuckets,
  };
}

export function rehydrateCloudGeneralStockReport(
  data: CloudGeneralStockReportDoc
): GeneralStockFileRecord {
  const resolvedDate =
    detectIsoDateFromFilename(data.fileName) ||
    detectIsoDateFromFilename(data.label) ||
    (data.detectedDate && /^\d{4}-\d{2}-\d{2}$/.test(data.detectedDate)
      ? data.detectedDate
      : null) ||
    getTodayIsoDate();

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: (data.buckets || []).length,
    colCount: 14,
    rows: [],
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: resolvedDate,
  };

  return {
    id: data.id,
    label: data.label,
    uploadedAtIso: data.uploadedAtIso,
    detectedDate: resolvedDate,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.uploadedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    cloudBuckets: data.buckets || [],
    cloudSampleRows: [],
    cloudHeaders: {
      pos: data.colPosHeader || 'Posição',
      colL: data.colLHeader || 'Coluna L',
      colM: data.colMHeader || 'Coluna M',
      colN: data.colNHeader || 'Diferença',
    },
    isCloudCompact: true,
  };
}

export function hydrateGeneralBundle(
  bundle: CloudTabGeneralStockBundleDoc | null,
  mapping: GeneralStockMappingConfig | null
): CloudGeneralStockLoadResult {
  if (!bundle || !Array.isArray(bundle.reports)) {
    return {
      exists: Boolean(mapping),
      isPublished: Boolean(mapping),
      ownerUid: null,
      reports: [],
      mapping,
    };
  }
  const reports: GeneralStockFileRecord[] = [];
  for (const item of bundle.reports) {
    const rehydrated = rehydrateCloudGeneralStockReport(item);
    if (!isInvalidLegacyGeneralDemoReport(rehydrated)) {
      reports.push(rehydrated);
    }
  }
  const deduped = deduplicateGeneralStockFilesByReportDate(reports);
  return {
    exists: true,
    isPublished: Boolean(bundle.isPublished ?? true),
    ownerUid: bundle.ownerUid || null,
    reports: sortGeneralStockFilesChronologically(deduped),
    mapping,
  };
}

function fitGeneralBundleUnderLimit(
  bundle: CloudTabGeneralStockBundleDoc
): CloudTabGeneralStockBundleDoc {
  const fits = (candidate: CloudTabGeneralStockBundleDoc) => {
    try {
      return JSON.stringify(candidate).length <= MAX_DOC_BYTES;
    } catch {
      return false;
    }
  };
  if (fits(bundle)) return bundle;

  // Collapse unmapped buckets by date if needed
  const collapsed = bundle.reports.map((rep) => {
    const map = new Map<string, GeneralStockCloudBucket>();
    for (const b of rep.buckets) {
      const cat = b.c || '';
      const k = `${b.d}__${cat}`;
      const ex = map.get(k);
      if (ex) {
        ex.ql += b.ql;
        ex.qm += b.qm;
        ex.n += b.n;
      } else {
        map.set(k, { ...b, p: cat || 'Não mapeado' });
      }
    }
    return { ...rep, buckets: Array.from(map.values()) };
  });

  const next: CloudTabGeneralStockBundleDoc = { ...bundle, reports: collapsed };
  if (fits(next)) return next;

  const trimmed = [...collapsed];
  while (trimmed.length > 1) {
    const candidate: CloudTabGeneralStockBundleDoc = { ...bundle, reports: trimmed };
    if (fits(candidate)) return candidate;
    trimmed.shift();
  }
  return { ...bundle, reports: trimmed };
}

export function readCachedCloudGeneralStock(
  panelId: string = DEFAULT_PANEL_ID
): CloudGeneralStockLoadResult | null {
  const docId = getTabDocIdForGeneralStock(panelId);
  const cachedBundle = readLocalJson<CloudTabGeneralStockBundleDoc>(
    `${LOCAL_CACHE_PREFIX}${docId}`
  );
  const cachedMapping = readCachedDeParaMapping();
  if (!cachedBundle && !cachedMapping) return null;
  return hydrateGeneralBundle(cachedBundle, cachedMapping);
}

export async function loadCloudGeneralStock(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudGeneralStockLoadResult> {
  const docId = getTabDocIdForGeneralStock(panelId);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  if (!forceServer && sessionReadCache.has(docId)) {
    return sessionReadCache.get(docId) as CloudGeneralStockLoadResult;
  }

  // At most 1 read for Estoque Geral tab doc + 1 read for panels/depara_mapa
  const tabRef = doc(db, 'panels', docId);
  const [tabSnap, cloudMapping] = await Promise.all([
    readSingleDocQuietly(tabRef, forceServer),
    loadCloudDeParaMapping(forceServer),
  ]);

  let bundle: CloudTabGeneralStockBundleDoc | null = null;
  if (tabSnap && tabSnap.exists()) {
    bundle = tabSnap.data() as CloudTabGeneralStockBundleDoc;
    writeLocalJson(cacheKey, bundle);
  } else {
    bundle = readLocalJson<CloudTabGeneralStockBundleDoc>(cacheKey);
  }

  const hydrated = hydrateGeneralBundle(bundle, cloudMapping);
  sessionReadCache.set(docId, hydrated);
  return hydrated;
}

export async function publishGeneralStockToCloud(
  panelId: string,
  reports: GeneralStockFileRecord[],
  mapping: GeneralStockMappingConfig | null,
  ownerUid: string,
  _previousReportHashes?: Map<string, string>,
  previousMappingHash?: string
): Promise<{ reportHashes: Map<string, string>; mappingHash: string }> {
  const docId = getTabDocIdForGeneralStock(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  const nextMappingHash = computeGeneralStockMappingHash(mapping);

  // 1. Save De/Para in 1 single JSON doc (panels/depara_mapa) only if changed
  if (mapping && mapping.rules.length > 0 && previousMappingHash !== nextMappingHash) {
    await saveCloudDeParaMapping(mapping, safeOwnerUid);
  }

  // 2. Save Estoque Geral consolidated summaries in 1 single doc for the tab
  const ordered = deduplicateGeneralStockFilesByReportDate(reports);
  const reportHashes = new Map<string, string>();
  const compactReports: CloudGeneralStockReportDoc[] = [];

  for (const rep of ordered) {
    const repId = sanitizeFirestoreId(rep.id);
    reportHashes.set(repId, computeGeneralStockReportHash(rep, mapping));
    compactReports.push(
      compactGeneralStockReportForCloud(rep, mapping, safePanelId, safeOwnerUid)
    );
  }

  const bundle = fitGeneralBundleUnderLimit({
    id: docId,
    panelId: safePanelId,
    tab: 'estoque_geral',
    ownerUid: safeOwnerUid,
    isPublished: true,
    reports: compactReports,
  });

  writeLocalJson(cacheKey, bundle);
  sessionReadCache.set(docId, hydrateGeneralBundle(bundle, mapping));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(ref, bundle as unknown as Record<string, unknown>);

  return {
    reportHashes,
    mappingHash: mapping ? nextMappingHash : '',
  };
}

export async function clearCloudGeneralStockReports(panelId: string): Promise<void> {
  const docId = getTabDocIdForGeneralStock(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  removeLocalJson(cacheKey);
  const emptyBundle: CloudTabGeneralStockBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab: 'estoque_geral',
    ownerUid: 'panel_admin',
    isPublished: true,
    reports: [],
  };
  sessionReadCache.set(docId, hydrateGeneralBundle(emptyBundle, readCachedDeParaMapping()));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(ref, emptyBundle as unknown as Record<string, unknown>);
}
