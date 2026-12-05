import * as XLSX from 'xlsx';
import type {
  ParsedCell,
  ParsedSheetData,
  SorterAlertTier,
  SorterCloudBucket,
  SorterCloudSampleRow,
  SorterCriteriaConfig,
  SorterRowRecord,
  SorterSavedSnapshot,
} from '../types/warehouse';
import {
  colLetterToIndex,
  parseFlexibleDate,
  parseFlexibleNumber,
} from './excelParser';
import {
  getOngoingDayCutoffIso,
  getSorterReportDateKey,
  subtractDaysIso,
} from './snapshotStorage';

export const CANONICAL_SORTERS = ['SORTER01', 'SORTER02', 'SORTER03'] as const;
export const HOURS_48 = 48;
export const HOURS_1_WEEK = 24 * 7; // 168h = 1 semana

export interface SorterTierBucketStats {
  tier: SorterAlertTier;
  totalF: number;
  totalG: number;
  diff: number;
  totalValue: number;
  rowCount: number;
}

export interface SorterEntitySummary {
  sorter: string;
  totalF: number;
  totalG: number;
  diff: number;
  totalValue: number;
  rowCount: number;
  decision48h: SorterTierBucketStats;
  critical7d: SorterTierBucketStats;
  adjustableOver7d: SorterTierBucketStats;
  undated: SorterTierBucketStats;
  highestAlertTier: SorterAlertTier | 'ok';
}

export interface SorterSubgroupSummary {
  estilo: string;
  avgUnitPrice: number;
  totalF: number;
  totalG: number;
  diff: number;
  totalValue: number;
  rowCount: number;
  decision48h: SorterTierBucketStats;
  critical7d: SorterTierBucketStats;
  adjustableOver7d: SorterTierBucketStats;
  undated: SorterTierBucketStats;
  highestAlertTier: SorterAlertTier | 'ok';
}

export interface SorterSetorSummary {
  setor: string;
  styleCount: number;
  subgroups: SorterSubgroupSummary[];
  totalF: number;
  totalG: number;
  diff: number;
  totalValue: number;
  rowCount: number;
  decision48h: SorterTierBucketStats;
  critical7d: SorterTierBucketStats;
  adjustableOver7d: SorterTierBucketStats;
  undated: SorterTierBucketStats;
  highestAlertTier: SorterAlertTier | 'ok';
}

export interface SorterAnalyzedRow extends SorterRowRecord {
  tier: SorterAlertTier;
  ageHours: number | null;
  ageLabel: string;
}

export interface SorterAnalyticsResult {
  geral: SorterEntitySummary;
  bySorter: SorterEntitySummary[];
  bySetor: SorterSetorSummary[];
  rows: SorterAnalyzedRow[];
  isSampledRowsOnly: boolean;
  headers: {
    c: string;
    dCol: string;
    e: string;
    f: string;
    g: string;
    h: string;
    d: string;
  };
  referenceMs: number;
  maxFileTimestampMs: number | null;
  availableSorters: string[];
  availableSetores: string[];
  diagnostics: {
    missingPriceCount: number;
    missingPriceDiff: number;
    negativeDiffCount: number;
    negativeDiffPieces: number;
    negativeDiffValue: number;
    positiveDiffValue: number;
  };
}

function emptyTierStats(tier: SorterAlertTier): SorterTierBucketStats {
  return {
    tier,
    totalF: 0,
    totalG: 0,
    diff: 0,
    totalValue: 0,
    rowCount: 0,
  };
}

function emptySummary(sorter: string): SorterEntitySummary {
  return {
    sorter,
    totalF: 0,
    totalG: 0,
    diff: 0,
    totalValue: 0,
    rowCount: 0,
    decision48h: emptyTierStats('decision_48h'),
    critical7d: emptyTierStats('critical_7d'),
    adjustableOver7d: emptyTierStats('adjustable_over_7d'),
    undated: emptyTierStats('undated'),
    highestAlertTier: 'ok',
  };
}

function emptySetorSummary(setor: string): SorterSetorSummary {
  return {
    setor,
    styleCount: 0,
    subgroups: [],
    totalF: 0,
    totalG: 0,
    diff: 0,
    totalValue: 0,
    rowCount: 0,
    decision48h: emptyTierStats('decision_48h'),
    critical7d: emptyTierStats('critical_7d'),
    adjustableOver7d: emptyTierStats('adjustable_over_7d'),
    undated: emptyTierStats('undated'),
    highestAlertTier: 'ok',
  };
}

function emptySubgroupSummary(estilo: string): SorterSubgroupSummary {
  return {
    estilo,
    avgUnitPrice: 0,
    totalF: 0,
    totalG: 0,
    diff: 0,
    totalValue: 0,
    rowCount: 0,
    decision48h: emptyTierStats('decision_48h'),
    critical7d: emptyTierStats('critical_7d'),
    adjustableOver7d: emptyTierStats('adjustable_over_7d'),
    undated: emptyTierStats('undated'),
    highestAlertTier: 'ok',
  };
}

export function normalizeSorterName(rawValue: unknown): string {
  const raw = String(rawValue ?? '').trim();
  if (!raw) return 'NÃO INFORMADO';

  const upper = raw
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  // Matches SORTE01, SORTER01, SORTER 1, SORTE-02, SRT03, etc.
  const sorterNumMatch = upper.match(/^(?:SORTE[R]?|SRT)[\s\-_]*0*(\d+)([A-Z]*)$/);
  if (sorterNumMatch && sorterNumMatch[1]) {
    const num = sorterNumMatch[1].padStart(2, '0');
    const suffix = sorterNumMatch[2] || '';
    return `SORTER${num}${suffix}`;
  }

  // Pure digit 1 / 01 / 2 / 3 in Column H
  const pureNum = upper.match(/^0*(\d+)$/);
  if (pureNum && pureNum[1]) {
    return `SORTER${pureNum[1].padStart(2, '0')}`;
  }

  return upper.slice(0, 40);
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function formatDurationLabel(hours: number): string {
  if (hours < 24) {
    const rounded = Math.round(hours * 10) / 10;
    return `${String(rounded).replace('.', ',')}h`;
  }
  const days = Math.floor(hours / 24);
  const remH = Math.round(hours - days * 24);
  return remH > 0 ? `${days}d ${remH}h` : `${days} dias`;
}

export function parseFlexibleDateTime(
  cell: ParsedCell | undefined,
  headerHint?: string
): {
  key: string;
  label: string;
  timestampMs: number | null;
  durationHours: number | null;
  hasTime: boolean;
  isCalendarDate: boolean;
} {
  if (!cell || (cell.raw === null && cell.formatted.trim() === '')) {
    return {
      key: 'SEM_DATA',
      label: 'Sem data',
      timestampMs: null,
      durationHours: null,
      hasTime: false,
      isCalendarDate: false,
    };
  }

  const formatted = cell.formatted.replace(/\u00A0/g, ' ').replace(/^'+/, '').trim();

  // 1. Excel serial date/time (or Excel elapsed duration [h]:mm:ss)
  if (typeof cell.raw === 'number' && Number.isFinite(cell.raw)) {
    const fmt = (cell.numFmt || '').trim();
    const isDurationFmt =
      /\[h\]/i.test(fmt) ||
      (/h/i.test(fmt) && !/(?:yyyy|yy|dd|d\/|\/m)/i.test(fmt) && cell.raw >= 0 && cell.raw < 1000);

    if (isDurationFmt && cell.raw >= 0 && cell.raw < 1000) {
      const hours = cell.raw * 24;
      return {
        key: `DUR_${Math.round(hours * 60)}`,
        label: formatted || formatDurationLabel(hours),
        timestampMs: null,
        durationHours: hours,
        hasTime: true,
        isCalendarDate: false,
      };
    }

    const looksLikeDateFmt = fmt
      ? XLSX.SSF.is_date(fmt) || /(?:dd|mm|yy|hh|ss)/i.test(fmt)
      : false;
    const looksLikeDateText = /^\d{1,4}[/.-]\d{1,2}(?:[/.-]\d{1,4})?/.test(formatted);
    const plausibleExcelSerial = cell.raw > 25000 && cell.raw < 80000;
    const isModernSerial =
      cell.raw >= 40000 &&
      cell.raw <= 55000 &&
      (!fmt || /^general$/i.test(fmt));

    if (looksLikeDateFmt || (plausibleExcelSerial && looksLikeDateText) || isModernSerial) {
      const parsed = XLSX.SSF.parse_date_code(cell.raw);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        const hh = parsed.H || 0;
        const mm = parsed.M || 0;
        const ss = Math.floor(parsed.S || 0);
        const hasTime = (cell.raw % 1) !== 0 || hh > 0 || mm > 0 || ss > 0;
        const dt = new Date(parsed.y, parsed.m - 1, parsed.d, hh, mm, ss);
        const dateKey = `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
        const dateLabel = hasTime
          ? `${pad2(parsed.d)}/${pad2(parsed.m)}/${parsed.y} ${pad2(hh)}:${pad2(mm)}`
          : `${pad2(parsed.d)}/${pad2(parsed.m)}/${parsed.y}`;
        return {
          key: hasTime ? `${dateKey}T${pad2(hh)}:${pad2(mm)}` : dateKey,
          label: dateLabel,
          timestampMs: dt.getTime(),
          durationHours: null,
          hasTime,
          isCalendarDate: true,
        };
      }
    }
  }

  // 2. Date instance
  if (cell.raw instanceof Date && !Number.isNaN(cell.raw.getTime())) {
    const y = cell.raw.getFullYear();
    const m = cell.raw.getMonth() + 1;
    const d = cell.raw.getDate();
    const hh = cell.raw.getHours();
    const mm = cell.raw.getMinutes();
    const hasTime = hh > 0 || mm > 0 || cell.raw.getSeconds() > 0;
    const dateKey = `${y}-${pad2(m)}-${pad2(d)}`;
    return {
      key: hasTime ? `${dateKey}T${pad2(hh)}:${pad2(mm)}` : dateKey,
      label: hasTime
        ? `${pad2(d)}/${pad2(m)}/${y} ${pad2(hh)}:${pad2(mm)}`
        : `${pad2(d)}/${pad2(m)}/${y}`,
      timestampMs: cell.raw.getTime(),
      durationHours: null,
      hasTime,
      isCalendarDate: true,
    };
  }

  // 3. String with optional time HH:MM(:SS)
  const str = (formatted || String(cell.raw ?? '').replace(/\u00A0/g, ' '))
    .replace(/^'+/, '')
    .trim();

  const timeMatch = str.match(/[\sT](\d{1,2}):(\d{2})(?::(\d{2}))?/);
  const hh = timeMatch ? Math.min(23, Number(timeMatch[1])) : 0;
  const mm = timeMatch ? Math.min(59, Number(timeMatch[2])) : 0;
  const ss = timeMatch && timeMatch[3] ? Math.min(59, Number(timeMatch[3])) : 0;
  const hasTime = Boolean(timeMatch);

  const baseDate = parseFlexibleDate(cell);
  if (baseDate.isCalendarDate) {
    const iso = baseDate.key.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (iso) {
      const y = Number(iso[1]);
      const m = Number(iso[2]);
      const d = Number(iso[3]);
      const dt = new Date(y, m - 1, d, hh, mm, ss);
      return {
        key: hasTime ? `${baseDate.key}T${pad2(hh)}:${pad2(mm)}` : baseDate.key,
        label: hasTime ? `${baseDate.label} ${pad2(hh)}:${pad2(mm)}` : baseDate.label,
        timestampMs: dt.getTime(),
        durationHours: null,
        hasTime,
        isCalendarDate: true,
      };
    }
  }

  // 4. Fallback: explicit elapsed duration strings (e.g. "72:15:00", "36h", "5 dias", "1 semana")
  const hmsMatch = str.match(/^(\d{1,5}):(\d{2})(?::(\d{2}))?$/);
  if (hmsMatch) {
    const hours =
      Number(hmsMatch[1]) +
      Number(hmsMatch[2]) / 60 +
      (hmsMatch[3] ? Number(hmsMatch[3]) / 3600 : 0);
    return {
      key: `DUR_${Math.round(hours * 60)}`,
      label: str,
      timestampMs: null,
      durationHours: hours,
      hasTime: true,
      isCalendarDate: false,
    };
  }

  const unitMatch = str
    .toLowerCase()
    .match(/^(\d+(?:[.,]\d+)?)\s*(h|hr|hrs|hora|horas|d|dia|dias|sem|semana|semanas)$/);
  if (unitMatch && unitMatch[1] && unitMatch[2]) {
    const val = Number(unitMatch[1].replace(',', '.'));
    const unit = unitMatch[2];
    const mult = unit.startsWith('sem') ? 168 : unit.startsWith('d') ? 24 : 1;
    const hours = val * mult;
    return {
      key: `DUR_${Math.round(hours * 60)}`,
      label: str,
      timestampMs: null,
      durationHours: hours,
      hasTime: true,
      isCalendarDate: false,
    };
  }

  // 5. Fallback: numeric column whose header explicitly denotes hours or days
  const upperHeader = (headerHint || '').toUpperCase();
  const pureNum =
    typeof cell.raw === 'number' && Number.isFinite(cell.raw)
      ? cell.raw
      : parseFlexibleNumber(str, false);
  if (Number.isFinite(pureNum) && pureNum >= 0 && pureNum < 10000) {
    if (/\b(?:HORAS?|HRS?|TEMPO|AGING)\b/.test(upperHeader)) {
      return {
        key: `DUR_${Math.round(pureNum * 60)}`,
        label: formatDurationLabel(pureNum),
        timestampMs: null,
        durationHours: pureNum,
        hasTime: true,
        isCalendarDate: false,
      };
    }
    if (/\b(?:DIAS?|DAYS?)\b/.test(upperHeader)) {
      const hours = pureNum * 24;
      return {
        key: `DUR_${Math.round(hours * 60)}`,
        label: formatDurationLabel(hours),
        timestampMs: null,
        durationHours: hours,
        hasTime: true,
        isCalendarDate: false,
      };
    }
  }

  return {
    key: baseDate.key,
    label: baseDate.label,
    timestampMs: null,
    durationHours: null,
    hasTime: false,
    isCalendarDate: false,
  };
}

export function detectDefaultSorterCriteria(
  sheet: ParsedSheetData | undefined | null
): SorterCriteriaConfig {
  const hasHeader = sheet ? sheet.hasDetectedHeader : true;
  // A regra do tempo na aba Sorter fica na Coluna J (índice 9)
  return {
    colFLetter: 'F',
    colGLetter: 'G',
    colHLetter: 'H',
    dateColLetter: 'J',
    hasHeaderRow: hasHeader,
    referenceMode: 'now',
  };
}

export function findBestSorterFGHSheetIndex(sheets: ParsedSheetData[]): number {
  if (sheets.length <= 1) return 0;
  let bestIdx = 0;
  let bestScore = -1;

  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (!sh || sh.rows.length === 0) continue;
    const startRow = sh.hasDetectedHeader ? 1 : 0;
    let fCount = 0;
    let gCount = 0;
    let sorterMatches = 0;

    for (let r = startRow; r < Math.min(sh.rows.length, startRow + 400); r++) {
      const row = sh.rows[r];
      if (!row) continue;
      const fTxt = row[5]?.formatted?.trim() || '';
      const gTxt = row[6]?.formatted?.trim() || '';
      const hTxt = row[7]?.formatted?.trim().toUpperCase() || '';
      if (fTxt !== '' && !Number.isNaN(parseFlexibleNumber(row[5]?.raw ?? fTxt, false))) {
        fCount++;
      }
      if (gTxt !== '' && !Number.isNaN(parseFlexibleNumber(row[6]?.raw ?? gTxt, false))) {
        gCount++;
      }
      if (/(?:SORTE|SRT)/.test(hTxt)) {
        sorterMatches += 3;
      } else if (hTxt !== '') {
        sorterMatches += 1;
      }
    }

    const score = fCount + gCount + sorterMatches * 2;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }

  return bestIdx;
}

export function extractSorterRawRows(
  sheet: ParsedSheetData,
  criteria: SorterCriteriaConfig
): {
  rows: SorterRowRecord[];
  maxFileTimestampMs: number | null;
  headers: { c: string; dCol: string; e: string; f: string; g: string; h: string; d: string };
} {
  const cIdx = 2; // Coluna C -> Setor
  const dStyleIdx = 3; // Coluna D -> Estilo
  const eIdx = 4; // Coluna E -> Preço Unitário
  const fIdx = colLetterToIndex(criteria.colFLetter || 'F');
  const gIdx = colLetterToIndex(criteria.colGLetter || 'G');
  const hIdx = colLetterToIndex(criteria.colHLetter || 'H');
  const dIdx = criteria.dateColLetter ? colLetterToIndex(criteria.dateColLetter) : -1;

  const headerRow = criteria.hasHeaderRow ? sheet.rows[0] : undefined;
  const getHeaderLabel = (idx: number, fallback: string) => {
    if (idx < 0) return fallback;
    const txt = headerRow?.[idx]?.formatted?.trim();
    return txt || fallback;
  };

  const headers = {
    c: getHeaderLabel(cIdx, 'SETOR'),
    dCol: getHeaderLabel(dStyleIdx, 'ESTILO'),
    e: getHeaderLabel(eIdx, 'PREÇO UNITÁRIO'),
    f: getHeaderLabel(fIdx, `Coluna ${criteria.colFLetter || 'F'}`),
    g: getHeaderLabel(gIdx, `Coluna ${criteria.colGLetter || 'G'}`),
    h: getHeaderLabel(hIdx, `Coluna ${criteria.colHLetter || 'H'}`),
    d: dIdx >= 0 ? getHeaderLabel(dIdx, `Coluna ${criteria.dateColLetter}`) : 'Sem coluna de data',
  };

  const startRow = criteria.hasHeaderRow ? 1 : 0;
  const rows: SorterRowRecord[] = [];
  let maxFileTimestampMs: number | null = null;

  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row || row.every((c) => (c?.formatted ?? '').trim() === '')) continue;

    const cCell = row[cIdx];
    const dStyleCell = row[dStyleIdx];
    const eCell = row[eIdx];
    const fCell = row[fIdx];
    const gCell = row[gIdx];
    const hCell = row[hIdx];
    const dCell = dIdx >= 0 ? row[dIdx] : undefined;

    const rawFStr = (fCell?.formatted || String(fCell?.raw ?? '')).trim();
    const rawGStr = (gCell?.formatted || String(gCell?.raw ?? '')).trim();
    const rawSorter = (hCell?.formatted || String(hCell?.raw ?? '')).trim();

    // Skip footer/empty summary lines where both F, G and H are blank
    if (!rawFStr && !rawGStr && !rawSorter) continue;

    // Skip Excel "Total Geral" / subtotal summary rows if Col H says TOTAL
    const upperSorterRaw = rawSorter.toUpperCase();
    if (/^(?:TOTAL(?:\s+GERAL)?|SUBTOTAL|SOMA|RESUMO)$/.test(upperSorterRaw)) continue;

    const rawSetor = (cCell?.formatted || String(cCell?.raw ?? '')).trim();
    const rawEstilo = (dStyleCell?.formatted || String(dStyleCell?.raw ?? '')).trim();
    const rawPriceStr = (eCell?.formatted || String(eCell?.raw ?? '')).trim();

    const pickNumericSource = (cell: ParsedCell | undefined, fallbackStr: string): unknown => {
      if (cell && cell.raw !== null && cell.raw !== undefined) {
        if (typeof cell.raw === 'number') {
          if (Number.isFinite(cell.raw)) return cell.raw;
        } else if (String(cell.raw).trim() !== '') {
          return cell.raw;
        }
      }
      return fallbackStr;
    };

    const setor = rawSetor ? rawSetor.toUpperCase() : 'NÃO INFORMADO';
    const estilo = rawEstilo || '—';

    const parsedPrice = parseFlexibleNumber(pickNumericSource(eCell, rawPriceStr), false);
    const unitPrice = Number.isFinite(parsedPrice)
      ? parsedPrice
      : parseFlexibleNumber(rawPriceStr, true);

    const parsedF = parseFlexibleNumber(pickNumericSource(fCell, rawFStr), false);
    const colF = Number.isFinite(parsedF)
      ? parsedF
      : parseFlexibleNumber(rawFStr, true);

    // Desconsiderar números negativos na Coluna F
    if (colF < 0) continue;

    const parsedG = parseFlexibleNumber(pickNumericSource(gCell, rawGStr), false);
    const colG = Number.isFinite(parsedG)
      ? parsedG
      : parseFlexibleNumber(rawGStr, true);

    const diff = colF - colG;
    if (colG < 0 || diff < 0) continue;
    const totalValue = diff * unitPrice;
    const sorter = normalizeSorterName(rawSorter);
    const parsedDate = parseFlexibleDateTime(dCell, headers.d);

    if (parsedDate.timestampMs !== null) {
      if (maxFileTimestampMs === null || parsedDate.timestampMs > maxFileTimestampMs) {
        maxFileTimestampMs = parsedDate.timestampMs;
      }
    }

    rows.push({
      rowNumber: r + 1,
      setor,
      estilo,
      unitPrice,
      sorter,
      rawSorter: rawSorter || sorter,
      colF,
      colG,
      diff,
      totalValue,
      dateKey: parsedDate.key,
      dateLabel: parsedDate.label,
      timestampMs: parsedDate.timestampMs,
      durationHours: parsedDate.durationHours,
      hasTime: parsedDate.hasTime,
      isCalendarDate: parsedDate.isCalendarDate,
    });
  }

  return { rows, maxFileTimestampMs, headers };
}

export function buildSorterCloudPayloadData(snapshot: SorterSavedSnapshot): {
  buckets: SorterCloudBucket[];
  sampleRows: SorterCloudSampleRow[];
  headers: { f: string; g: string; h: string; d: string };
  maxFileTimestampMs: number | null;
} {
  if (snapshot.isCloudCompact && snapshot.cloudBuckets) {
    return {
      buckets: snapshot.cloudBuckets.filter((b) => b.f >= 0 && b.g >= 0 && b.f - b.g >= 0),
      sampleRows: (snapshot.cloudSampleRows || []).filter(
        (sr) => sr.f >= 0 && sr.g >= 0 && sr.f - sr.g >= 0
      ),
      headers: snapshot.cloudHeaders || {
        f: `Coluna ${snapshot.criteria.colFLetter}`,
        g: `Coluna ${snapshot.criteria.colGLetter}`,
        h: `Coluna ${snapshot.criteria.colHLetter}`,
        d: snapshot.criteria.dateColLetter
          ? `Coluna ${snapshot.criteria.dateColLetter}`
          : 'Sem data',
      },
      maxFileTimestampMs: snapshot.maxFileTimestampMs ?? null,
    };
  }

  const sheet =
    snapshot.workbook.sheets[snapshot.selectedSheetIndex] || snapshot.workbook.sheets[0];
  if (!sheet) {
    return {
      buckets: [],
      sampleRows: [],
      headers: { f: 'Coluna F', g: 'Coluna G', h: 'Coluna H', d: 'Data' },
      maxFileTimestampMs: null,
    };
  }

  const extracted = extractSorterRawRows(sheet, snapshot.criteria);

  const encodeTimestampOrDuration = (row: SorterRowRecord): number => {
    if (row.timestampMs !== null && row.timestampMs > 0) return row.timestampMs;
    if (row.durationHours !== null && row.durationHours !== undefined && row.durationHours >= 0) {
      return row.durationHours === 0 ? -1 : -Math.max(2, Math.round(row.durationHours * 3600000));
    }
    return 0;
  };

  const buildBuckets = (mode: 'full' | 'day_estilo' | 'setor_only'): SorterCloudBucket[] => {
    const map = new Map<string, SorterCloudBucket>();
    for (const row of extracted.rows) {
      const includeEstilo = mode !== 'setor_only';
      const dateBucket =
        mode === 'day_estilo'
          ? getSorterCalendarDayInfo(
              row.timestampMs,
              row.isCalendarDate,
              row.dateKey,
              row.dateLabel
            ).key
          : row.dateKey;
      const key = includeEstilo
        ? `${row.sorter}__${row.setor}__${row.estilo}__${dateBucket}`
        : `${row.sorter}__${row.setor}__${dateBucket}`;
      const existing = map.get(key);
      if (existing) {
        existing.f += row.colF;
        existing.g += row.colG;
        existing.v = (existing.v || 0) + row.totalValue;
        existing.n += 1;
        const curDiff = existing.f - existing.g;
        if (curDiff !== 0) {
          existing.u = existing.v / curDiff;
        }
      } else {
        map.set(key, {
          s: row.sorter.slice(0, 48),
          d: row.dateKey.slice(0, 32),
          l: row.dateLabel.slice(0, 32),
          t: encodeTimestampOrDuration(row),
          h: row.hasTime,
          c: row.isCalendarDate,
          f: row.colF,
          g: row.colG,
          n: 1,
          st: row.setor.slice(0, 40),
          ...(includeEstilo ? { es: row.estilo.slice(0, 48) } : {}),
          u: row.unitPrice,
          v: row.totalValue,
        });
      }
    }
    return Array.from(map.values());
  };

  let buckets = buildBuckets('full');
  if (buckets.length > 4500) {
    buckets = buildBuckets('day_estilo');
  }
  if (buckets.length > 4500) {
    buckets = buildBuckets('setor_only');
  }
  if (buckets.length > 5000) {
    buckets = buckets.sort((a, b) => b.t - a.t).slice(0, 5000);
  }

  const sampleRows: SorterCloudSampleRow[] = [];
  if (extracted.rows.length > 0) {
    const step = Math.max(1, Math.floor(extracted.rows.length / 450));
    for (let i = 0; i < extracted.rows.length && sampleRows.length < 500; i += step) {
      const row = extracted.rows[i];
      if (!row) continue;
      sampleRows.push({
        r: row.rowNumber,
        s: row.sorter.slice(0, 48),
        d: row.dateLabel.slice(0, 32),
        t: encodeTimestampOrDuration(row),
        f: row.colF,
        g: row.colG,
        diff: row.diff,
        st: row.setor.slice(0, 40),
        es: row.estilo.slice(0, 48),
        u: row.unitPrice,
        v: row.totalValue,
      });
    }
  }

  return {
    buckets,
    sampleRows,
    headers: {
      f: extracted.headers.f,
      g: extracted.headers.g,
      h: extracted.headers.h,
      d: extracted.headers.d,
    },
    maxFileTimestampMs: extracted.maxFileTimestampMs,
  };
}

export function classifyAgeTier(
  timestampMs: number | null,
  hasTime: boolean,
  referenceMs: number,
  durationHours?: number | null
): { tier: SorterAlertTier; ageHours: number | null; ageLabel: string } {
  if (durationHours !== undefined && durationHours !== null && Number.isFinite(durationHours) && durationHours >= 0) {
    const tier: SorterAlertTier =
      durationHours <= HOURS_48
        ? 'decision_48h'
        : durationHours <= HOURS_1_WEEK
          ? 'critical_7d'
          : 'adjustable_over_7d';
    const ageLabel = formatDurationLabel(durationHours);
    return { tier, ageHours: durationHours, ageLabel };
  }

  if (timestampMs === null || !Number.isFinite(timestampMs) || timestampMs <= 0) {
    return { tier: 'undated', ageHours: null, ageLabel: 'Sem data' };
  }

  const effectiveRefMs = referenceMs;
  if (!hasTime) {
    // Compare calendar day start vs reference day start for clean 48h (<=2d) and 1-week (<=7d) boundaries
    const refDt = new Date(referenceMs);
    const refDayStart = new Date(
      refDt.getFullYear(),
      refDt.getMonth(),
      refDt.getDate()
    ).getTime();
    const rowDt = new Date(timestampMs);
    const rowDayStart = new Date(
      rowDt.getFullYear(),
      rowDt.getMonth(),
      rowDt.getDate()
    ).getTime();
    const diffDays = Math.max(0, Math.round((refDayStart - rowDayStart) / 86400000));
    const ageHours = diffDays * 24;
    const tier: SorterAlertTier =
      ageHours <= HOURS_48
        ? 'decision_48h'
        : ageHours <= HOURS_1_WEEK
          ? 'critical_7d'
          : 'adjustable_over_7d';
    const ageLabel =
      diffDays === 0 ? 'Hoje (0d)' : diffDays === 1 ? '1 dia (24h)' : `${diffDays} dias`;
    return { tier, ageHours, ageLabel };
  }

  const diffHours = Math.max(0, (effectiveRefMs - timestampMs) / (1000 * 60 * 60));
  const tier: SorterAlertTier =
    diffHours <= HOURS_48
      ? 'decision_48h'
      : diffHours <= HOURS_1_WEEK
        ? 'critical_7d'
        : 'adjustable_over_7d';

  const ageLabel =
    diffHours < 24
      ? `${Math.round(diffHours)}h`
      : diffHours <= 48
        ? `${Math.round(diffHours)}h (${(diffHours / 24).toFixed(1).replace('.', ',')}d)`
        : `${Math.floor(diffHours / 24)} dias`;

  return { tier, ageHours: diffHours, ageLabel };
}

function addIntoSummary(
  summary: {
    totalF: number;
    totalG: number;
    diff: number;
    totalValue: number;
    rowCount: number;
    decision48h: SorterTierBucketStats;
    critical7d: SorterTierBucketStats;
    adjustableOver7d: SorterTierBucketStats;
    undated: SorterTierBucketStats;
  },
  tier: SorterAlertTier,
  colF: number,
  colG: number,
  rowCount: number,
  totalValue: number
) {
  const diff = colF - colG;
  summary.totalF += colF;
  summary.totalG += colG;
  summary.diff += diff;
  summary.totalValue += totalValue;
  summary.rowCount += rowCount;

  if (tier !== 'undated' && diff < 0) {
    return;
  }

  const target =
    tier === 'decision_48h'
      ? summary.decision48h
      : tier === 'critical_7d'
        ? summary.critical7d
        : tier === 'adjustable_over_7d'
          ? summary.adjustableOver7d
          : summary.undated;

  target.totalF += colF;
  target.totalG += colG;
  target.diff += diff;
  target.totalValue += totalValue;
  target.rowCount += rowCount;
}

function finalizeHighestTier(summary: {
  adjustableOver7d: SorterTierBucketStats;
  critical7d: SorterTierBucketStats;
  decision48h: SorterTierBucketStats;
  undated: SorterTierBucketStats;
  highestAlertTier: SorterAlertTier | 'ok';
}) {
  if (summary.adjustableOver7d.diff !== 0) {
    summary.highestAlertTier = 'adjustable_over_7d';
    return;
  }
  if (summary.critical7d.diff !== 0) {
    summary.highestAlertTier = 'critical_7d';
    return;
  }
  if (summary.decision48h.diff !== 0) {
    summary.highestAlertTier = 'decision_48h';
    return;
  }
  if (summary.undated.diff !== 0) {
    summary.highestAlertTier = 'undated';
    return;
  }
  summary.highestAlertTier = 'ok';
}

export interface SorterAvailableDayOption {
  key: string;
  label: string;
  sortValue: number;
  isCalendarDate: boolean;
}

export function getSorterCalendarDayInfo(
  timestampMs: number | null,
  isCalendarDate: boolean,
  dateKey: string,
  _dateLabel?: string
): SorterAvailableDayOption {
  if (timestampMs !== null && Number.isFinite(timestampMs) && timestampMs > 0) {
    const dt = new Date(timestampMs);
    const y = dt.getFullYear();
    const m = dt.getMonth() + 1;
    const d = dt.getDate();
    return {
      key: `${y}-${pad2(m)}-${pad2(d)}`,
      label: `${pad2(d)}/${pad2(m)}/${y}`,
      sortValue: y * 10000 + m * 100 + d,
      isCalendarDate: true,
    };
  }

  if (isCalendarDate) {
    const iso = String(dateKey || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (iso) {
      const y = Number(iso[1]);
      const m = Number(iso[2]);
      const d = Number(iso[3]);
      return {
        key: `${iso[1]}-${iso[2]}-${iso[3]}`,
        label: `${iso[3]}/${iso[2]}/${iso[1]}`,
        sortValue: y * 10000 + m * 100 + d,
        isCalendarDate: true,
      };
    }
  }

  return {
    key: 'SEM_DATA',
    label: 'Sem data',
    sortValue: Number.MAX_SAFE_INTEGER,
    isCalendarDate: false,
  };
}

export function extractSorterAvailableDays(
  snapshot: SorterSavedSnapshot | null | undefined
): SorterAvailableDayOption[] {
  if (!snapshot) return [];
  const dayMap = new Map<string, SorterAvailableDayOption>();

  if (snapshot.isCloudCompact && snapshot.cloudBuckets) {
    for (const b of snapshot.cloudBuckets) {
      if (b.f < 0 || b.g < 0 || b.f - b.g < 0) continue;
      const info = getSorterCalendarDayInfo(b.t > 0 ? b.t : null, b.c, b.d, b.l);
      if (!dayMap.has(info.key)) {
        dayMap.set(info.key, info);
      }
    }
  } else {
    const sheet =
      snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
      snapshot.workbook.sheets[0];
    if (sheet) {
      const ext = extractSorterRawRows(sheet, snapshot.criteria);
      for (const row of ext.rows) {
        const info = getSorterCalendarDayInfo(
          row.timestampMs,
          row.isCalendarDate,
          row.dateKey,
          row.dateLabel
        );
        if (!dayMap.has(info.key)) {
          dayMap.set(info.key, info);
        }
      }
    }
  }

  const calendarKeys = Array.from(dayMap.values())
    .filter((d) => d.isCalendarDate)
    .map((d) => d.key);
  const reportDateIso = getSorterReportDateKey(snapshot);
  const cutoffIso =
    calendarKeys.length > 0
      ? getOngoingDayCutoffIso(snapshot.extractedAtIso, calendarKeys, { reportDateIso })
      : null;

  return Array.from(dayMap.values())
    .filter((d) => !cutoffIso || !d.isCalendarDate || d.key < cutoffIso)
    .sort((a, b) => {
      if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
      return a.label.localeCompare(b.label, 'pt-BR');
    });
}

export interface SorterAnalyticsFilterOptions {
  overrideRefMs?: number;
  selectedDateKeys?: string[];
  selectedSorter?: string;
}

export function extractSorterAnalytics(
  snapshot: SorterSavedSnapshot,
  options?: number | SorterAnalyticsFilterOptions
): SorterAnalyticsResult {
  const opts: SorterAnalyticsFilterOptions =
    typeof options === 'number' ? { overrideRefMs: options } : options || {};
  const overrideRefMs = opts.overrideRefMs;
  const dateFilterSet =
    opts.selectedDateKeys && opts.selectedDateKeys.length > 0
      ? new Set(opts.selectedDateKeys)
      : null;
  const sorterFilter =
    opts.selectedSorter && opts.selectedSorter !== 'ALL' ? opts.selectedSorter : null;

  const isCompactCloud = Boolean(snapshot.isCloudCompact && snapshot.cloudBuckets);

  let headers: SorterAnalyticsResult['headers'] = {
    c: 'SETOR',
    dCol: 'ESTILO',
    e: 'PREÇO UNITÁRIO',
    f: snapshot.cloudHeaders?.f || `Coluna ${snapshot.criteria.colFLetter}`,
    g: snapshot.cloudHeaders?.g || `Coluna ${snapshot.criteria.colGLetter}`,
    h: snapshot.cloudHeaders?.h || `Coluna ${snapshot.criteria.colHLetter}`,
    d:
      snapshot.cloudHeaders?.d ||
      (snapshot.criteria.dateColLetter
        ? `Coluna ${snapshot.criteria.dateColLetter}`
        : 'Sem coluna de data'),
  };
  let maxFileTimestampMs: number | null = null;

  let rawRows: SorterRowRecord[] = [];
  let cloudBuckets: SorterCloudBucket[] = [];

  if (isCompactCloud) {
    const allBuckets = (snapshot.cloudBuckets || []).filter(
      (b) => b.f >= 0 && b.g >= 0 && b.f - b.g >= 0
    );
    const calendarKeys = new Set<string>();
    for (const b of allBuckets) {
      const info = getSorterCalendarDayInfo(b.t > 0 ? b.t : null, b.c, b.d, b.l);
      if (info.isCalendarDate) calendarKeys.add(info.key);
    }
    const reportDateIso = getSorterReportDateKey(snapshot);
    const cutoffIso =
      calendarKeys.size > 0
        ? getOngoingDayCutoffIso(snapshot.extractedAtIso, calendarKeys, { reportDateIso })
        : null;

    cloudBuckets = cutoffIso
      ? allBuckets.filter((b) => {
          const info = getSorterCalendarDayInfo(b.t > 0 ? b.t : null, b.c, b.d, b.l);
          return !info.isCalendarDate || info.key < cutoffIso;
        })
      : allBuckets;

    for (const b of cloudBuckets) {
      if (b.t > 0 && (maxFileTimestampMs === null || b.t > maxFileTimestampMs)) {
        maxFileTimestampMs = b.t;
      }
    }
    rawRows = (snapshot.cloudSampleRows || [])
      .filter((sr) => sr.f >= 0 && sr.g >= 0 && sr.f - sr.g >= 0)
      .map((sr) => {
        const diff = sr.f - sr.g;
        const unitPrice = sr.u ?? 0;
        const totalValue = sr.v ?? diff * unitPrice;
        return {
          rowNumber: sr.r,
          setor: sr.st || 'NÃO INFORMADO',
          estilo: sr.es || '—',
          unitPrice,
          sorter: sr.s,
          rawSorter: sr.s,
          colF: sr.f,
          colG: sr.g,
          diff,
          totalValue,
          dateKey: sr.d,
          dateLabel: sr.d,
          timestampMs: sr.t > 0 ? sr.t : null,
          durationHours: sr.t < 0 ? (sr.t === -1 ? 0 : Math.abs(sr.t) / 3600000) : null,
          hasTime: sr.t < 0 || /\d{1,2}:\d{2}/.test(sr.d),
          isCalendarDate: sr.t > 0,
        };
      })
      .filter((r) => {
        if (!cutoffIso) return true;
        const info = getSorterCalendarDayInfo(r.timestampMs, r.isCalendarDate, r.dateKey, r.dateLabel);
        return !info.isCalendarDate || info.key < cutoffIso;
      });
  } else {
    const sheet =
      snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
      snapshot.workbook.sheets[0];
    if (sheet) {
      const ext = extractSorterRawRows(sheet, snapshot.criteria);
      headers = ext.headers;
      const calendarKeys = new Set<string>();
      for (const r of ext.rows) {
        const info = getSorterCalendarDayInfo(r.timestampMs, r.isCalendarDate, r.dateKey, r.dateLabel);
        if (info.isCalendarDate) calendarKeys.add(info.key);
      }
      const reportDateIso = getSorterReportDateKey(snapshot);
      const cutoffIso =
        calendarKeys.size > 0
          ? getOngoingDayCutoffIso(snapshot.extractedAtIso, calendarKeys, { reportDateIso })
          : null;
      rawRows = cutoffIso
        ? ext.rows.filter((r) => {
            const info = getSorterCalendarDayInfo(r.timestampMs, r.isCalendarDate, r.dateKey, r.dateLabel);
            return !info.isCalendarDate || info.key < cutoffIso;
          })
        : ext.rows;
      for (const r of rawRows) {
        if (r.timestampMs !== null && (maxFileTimestampMs === null || r.timestampMs > maxFileTimestampMs)) {
          maxFileTimestampMs = r.timestampMs;
        }
      }
    }
  }

  const referenceMs =
    overrideRefMs ??
    (snapshot.criteria.referenceMode === 'file_max' && maxFileTimestampMs !== null
      ? maxFileTimestampMs
      : Date.now());

  const geral = emptySummary('GERAL');
  const sorterMap = new Map<string, SorterEntitySummary>();
  for (const canonical of CANONICAL_SORTERS) {
    sorterMap.set(canonical, emptySummary(canonical));
  }
  const setorMap = new Map<string, SorterSetorSummary>();
  const setorSubgroupMaps = new Map<
    string,
    Map<
      string,
      {
        summary: SorterSubgroupSummary;
        diffPriceSum: number;
        diffWeight: number;
        priceSum: number;
        priceWeight: number;
      }
    >
  >();
  const allSortersSet = new Set<string>(CANONICAL_SORTERS);
  const allSetoresSet = new Set<string>();

  const recordSubgroup = (
    setorName: string,
    estiloName: string,
    tier: SorterAlertTier,
    colF: number,
    colG: number,
    rowCount: number,
    totalValue: number,
    unitPrice: number
  ) => {
    let subMap = setorSubgroupMaps.get(setorName);
    if (!subMap) {
      subMap = new Map();
      setorSubgroupMaps.set(setorName, subMap);
    }
    const normalizedEstilo = (estiloName || '—').trim() || '—';
    let entry = subMap.get(normalizedEstilo);
    if (!entry) {
      entry = {
        summary: emptySubgroupSummary(normalizedEstilo),
        diffPriceSum: 0,
        diffWeight: 0,
        priceSum: 0,
        priceWeight: 0,
      };
      subMap.set(normalizedEstilo, entry);
    }
    addIntoSummary(entry.summary, tier, colF, colG, rowCount, totalValue);
    const absDiff = Math.abs(colF - colG);
    if (absDiff > 0) {
      const effectivePrice =
        Number.isFinite(unitPrice) && unitPrice > 0
          ? unitPrice
          : Math.abs(totalValue / absDiff);
      if (Number.isFinite(effectivePrice) && effectivePrice > 0) {
        entry.diffPriceSum += effectivePrice * absDiff;
        entry.diffWeight += absDiff;
      }
    }
    if (Number.isFinite(unitPrice) && unitPrice > 0) {
      entry.priceSum += unitPrice * Math.max(1, rowCount);
      entry.priceWeight += Math.max(1, rowCount);
    }
  };

  const diagnostics = {
    missingPriceCount: 0,
    missingPriceDiff: 0,
    negativeDiffCount: 0,
    negativeDiffPieces: 0,
    negativeDiffValue: 0,
    positiveDiffValue: 0,
  };

  if (isCompactCloud) {
    for (const b of cloudBuckets) {
      allSortersSet.add(b.s);
      const setorName = (b.st || 'NÃO INFORMADO').trim() || 'NÃO INFORMADO';
      allSetoresSet.add(setorName);

      if (dateFilterSet) {
        const dayInfo = getSorterCalendarDayInfo(b.t > 0 ? b.t : null, b.c, b.d, b.l);
        if (!dateFilterSet.has(dayInfo.key)) continue;
      }

      const rowDiff = b.f - b.g;
      const rowVal = b.v ?? rowDiff * (b.u ?? 0);
      const durH = b.t < 0 ? (b.t === -1 ? 0 : Math.abs(b.t) / 3600000) : null;
      const { tier } = classifyAgeTier(b.t > 0 ? b.t : null, b.h, referenceMs, durH);

      let sEntry = sorterMap.get(b.s);
      if (!sEntry) {
        sEntry = emptySummary(b.s);
        sorterMap.set(b.s, sEntry);
      }
      addIntoSummary(sEntry, tier, b.f, b.g, b.n, rowVal);

      if (!sorterFilter || b.s === sorterFilter) {
        addIntoSummary(geral, tier, b.f, b.g, b.n, rowVal);

        if (rowDiff !== 0 && (b.u ?? 0) === 0 && rowVal === 0) {
          diagnostics.missingPriceCount += b.n;
          diagnostics.missingPriceDiff += rowDiff;
        }
        if (rowDiff < 0) {
          diagnostics.negativeDiffCount += b.n;
          diagnostics.negativeDiffPieces += rowDiff;
          diagnostics.negativeDiffValue += rowVal;
        } else if (rowDiff > 0) {
          diagnostics.positiveDiffValue += rowVal;
        }

        let stEntry = setorMap.get(setorName);
        if (!stEntry) {
          stEntry = emptySetorSummary(setorName);
          setorMap.set(setorName, stEntry);
        }
        addIntoSummary(stEntry, tier, b.f, b.g, b.n, rowVal);
        if (b.es) {
          recordSubgroup(setorName, b.es, tier, b.f, b.g, b.n, rowVal, b.u ?? 0);
        }
      }
    }
  } else {
    for (const row of rawRows) {
      allSortersSet.add(row.sorter);
      allSetoresSet.add(row.setor);

      if (dateFilterSet) {
        const dayInfo = getSorterCalendarDayInfo(
          row.timestampMs,
          row.isCalendarDate,
          row.dateKey,
          row.dateLabel
        );
        if (!dateFilterSet.has(dayInfo.key)) continue;
      }

      const { tier } = classifyAgeTier(
        row.timestampMs,
        row.hasTime,
        referenceMs,
        row.durationHours
      );

      let sEntry = sorterMap.get(row.sorter);
      if (!sEntry) {
        sEntry = emptySummary(row.sorter);
        sorterMap.set(row.sorter, sEntry);
      }
      addIntoSummary(sEntry, tier, row.colF, row.colG, 1, row.totalValue);

      if (!sorterFilter || row.sorter === sorterFilter) {
        addIntoSummary(geral, tier, row.colF, row.colG, 1, row.totalValue);

        if (row.diff !== 0 && row.unitPrice === 0) {
          diagnostics.missingPriceCount += 1;
          diagnostics.missingPriceDiff += row.diff;
        }
        if (row.diff < 0) {
          diagnostics.negativeDiffCount += 1;
          diagnostics.negativeDiffPieces += row.diff;
          diagnostics.negativeDiffValue += row.totalValue;
        } else if (row.diff > 0) {
          diagnostics.positiveDiffValue += row.totalValue;
        }

        let stEntry = setorMap.get(row.setor);
        if (!stEntry) {
          stEntry = emptySetorSummary(row.setor);
          setorMap.set(row.setor, stEntry);
        }
        addIntoSummary(stEntry, tier, row.colF, row.colG, 1, row.totalValue);
        recordSubgroup(
          row.setor,
          row.estilo,
          tier,
          row.colF,
          row.colG,
          1,
          row.totalValue,
          row.unitPrice
        );
      }
    }
  }

  finalizeHighestTier(geral);
  const bySorter = Array.from(sorterMap.values());
  for (const s of bySorter) {
    finalizeHighestTier(s);
  }
  bySorter.sort((a, b) => sortSorters(a.sorter, b.sorter));

  const filteredRawRows = rawRows.filter((r) => {
    if (sorterFilter && r.sorter !== sorterFilter) return false;
    if (dateFilterSet) {
      const dayInfo = getSorterCalendarDayInfo(
        r.timestampMs,
        r.isCalendarDate,
        r.dateKey,
        r.dateLabel
      );
      if (!dateFilterSet.has(dayInfo.key)) return false;
    }
    return true;
  });

  const analyzedRows: SorterAnalyzedRow[] = filteredRawRows.map((r) => {
    const age = classifyAgeTier(r.timestampMs, r.hasTime, referenceMs, r.durationHours);
    return {
      ...r,
      tier: age.tier,
      ageHours: age.ageHours,
      ageLabel: age.ageLabel,
    };
  });

  if (isCompactCloud && setorSubgroupMaps.size === 0 && analyzedRows.length > 0) {
    for (const r of analyzedRows) {
      if (setorMap.has(r.setor)) {
        recordSubgroup(
          r.setor,
          r.estilo,
          r.tier,
          r.colF,
          r.colG,
          1,
          r.totalValue,
          r.unitPrice
        );
      }
    }
  }

  const bySetor = Array.from(setorMap.values());
  for (const st of bySetor) {
    const subMap = setorSubgroupMaps.get(st.setor);
    if (subMap) {
      const subs: SorterSubgroupSummary[] = [];
      for (const { summary, diffPriceSum, diffWeight, priceSum, priceWeight } of subMap.values()) {
        finalizeHighestTier(summary);
        summary.avgUnitPrice =
          summary.diff !== 0 && summary.totalValue / summary.diff > 0
            ? summary.totalValue / summary.diff
            : diffWeight > 0
              ? diffPriceSum / diffWeight
              : priceWeight > 0
                ? priceSum / priceWeight
                : 0;
        subs.push(summary);
      }
      subs.sort((a, b) => {
        const valA = Math.abs(a.adjustableOver7d.totalValue) + Math.abs(a.totalValue);
        const valB = Math.abs(b.adjustableOver7d.totalValue) + Math.abs(b.totalValue);
        if (Math.abs(valB - valA) > 0.01) return valB - valA;
        const diffGap = Math.abs(b.diff) - Math.abs(a.diff);
        if (diffGap !== 0) return diffGap;
        return a.estilo.localeCompare(b.estilo, 'pt-BR');
      });
      st.subgroups = subs;
      st.styleCount = subs.length;
    }
    finalizeHighestTier(st);
  }
  bySetor.sort((a, b) => {
    const valA = Math.abs(a.adjustableOver7d.totalValue) + Math.abs(a.totalValue);
    const valB = Math.abs(b.adjustableOver7d.totalValue) + Math.abs(b.totalValue);
    if (Math.abs(valB - valA) > 0.01) return valB - valA;
    const diffGap = Math.abs(b.diff) - Math.abs(a.diff);
    if (diffGap !== 0) return diffGap;
    return a.setor.localeCompare(b.setor, 'pt-BR');
  });

  const availableSorters = Array.from(allSortersSet).sort(sortSorters);
  const availableSetores = Array.from(allSetoresSet).sort((a, b) =>
    a.localeCompare(b, 'pt-BR', { numeric: true })
  );

  return {
    geral,
    bySorter,
    bySetor,
    rows: analyzedRows,
    isSampledRowsOnly: isCompactCloud && geral.rowCount > analyzedRows.length,
    headers,
    referenceMs,
    maxFileTimestampMs,
    availableSorters,
    availableSetores,
    diagnostics,
  };
}

export interface SorterDailyHistorySorterDelta {
  sorter: string;
  prevDiff: number;
  currDiff: number;
  deltaDiff: number;
  prevValue: number;
  currValue: number;
  deltaValue: number;
}

export interface SorterDailyHistoryRow {
  snapshot: SorterSavedSnapshot;
  dateKey: string;
  dateLabel: string;
  shortDate: string;
  totalF: number;
  totalG: number;
  diff: number;
  totalValue: number;
  adjustableDiff: number;
  adjustableValue: number;
  decision48hDiff: number;
  critical7dDiff: number;
  prevDiff: number | null;
  prevValue: number | null;
  deltaDiff: number | null;
  deltaValue: number | null;
  deltaAdjustableDiff: number | null;
  sorterDeltas: SorterDailyHistorySorterDelta[];
}

export interface SorterCompareSubgroupRow {
  estilo: string;
  beforeF: number;
  beforeG: number;
  beforeDiff: number;
  beforeValue: number;
  afterF: number;
  afterG: number;
  afterDiff: number;
  afterValue: number;
  deltaDiff: number;
  deltaValue: number;
  beforeAdjustableDiff: number;
  afterAdjustableDiff: number;
  deltaAdjustableDiff: number;
}

export interface SorterCompareGroupRow {
  setor: string;
  beforeF: number;
  beforeG: number;
  beforeDiff: number;
  beforeValue: number;
  afterF: number;
  afterG: number;
  afterDiff: number;
  afterValue: number;
  deltaDiff: number;
  deltaValue: number;
  beforeAdjustableDiff: number;
  afterAdjustableDiff: number;
  deltaAdjustableDiff: number;
  subgroups: SorterCompareSubgroupRow[];
}

export interface SorterCompareSorterRow {
  sorter: string;
  beforeF: number;
  beforeG: number;
  beforeDiff: number;
  beforeValue: number;
  afterF: number;
  afterG: number;
  afterDiff: number;
  afterValue: number;
  deltaDiff: number;
  deltaValue: number;
  beforeAdjustableDiff: number;
  afterAdjustableDiff: number;
  deltaAdjustableDiff: number;
}

export interface SorterComparisonResult {
  beforeLabel: string;
  afterLabel: string;
  totals: {
    beforeF: number;
    beforeG: number;
    beforeDiff: number;
    beforeValue: number;
    beforeAdjustableDiff: number;
    afterF: number;
    afterG: number;
    afterDiff: number;
    afterValue: number;
    afterAdjustableDiff: number;
    deltaF: number;
    deltaG: number;
    deltaDiff: number;
    deltaValue: number;
    deltaAdjustableDiff: number;
  };
  bySorter: SorterCompareSorterRow[];
  byGroup: SorterCompareGroupRow[];
}

function formatIsoToShortPt(isoDate: string): string {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate;
  return `${m[3]}/${m[2]}`;
}

function formatIsoToFullPt(isoDate: string): string {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate;
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function sortSorters(aName: string, bName: string): number {
  const idxA = CANONICAL_SORTERS.indexOf(aName as (typeof CANONICAL_SORTERS)[number]);
  const idxB = CANONICAL_SORTERS.indexOf(bName as (typeof CANONICAL_SORTERS)[number]);
  if (idxA !== -1 && idxB !== -1) return idxA - idxB;
  if (idxA !== -1) return -1;
  if (idxB !== -1) return 1;
  return aName.localeCompare(bName, 'pt-BR', { numeric: true });
}

function getEffectiveSorterDateIso(snapshot: SorterSavedSnapshot): string {
  const reportDate = getSorterReportDateKey(snapshot);
  const avail = extractSorterAvailableDays(snapshot).filter((d) => d.isCalendarDate);
  if (avail.length > 0) {
    return subtractDaysIso(reportDate, 1);
  }
  return reportDate;
}

export function computeSorterDailyHistory(
  snapshots: SorterSavedSnapshot[],
  options?: { sorterFilter?: string; selectedDateKeys?: string[] }
): {
  rows: SorterDailyHistoryRow[];
  periodSummary: {
    firstDateLabel: string;
    lastDateLabel: string;
    firstDiff: number;
    lastDiff: number;
    netDeltaDiff: number;
    firstValue: number;
    lastValue: number;
    netDeltaValue: number;
  } | null;
} {
  if (snapshots.length === 0) return { rows: [], periodSummary: null };
  const dateKeyById = new Map<string, string>();
  for (const s of snapshots) {
    dateKeyById.set(s.id, getEffectiveSorterDateIso(s));
  }
  const ordered = [...snapshots].sort((a, b) => {
    const ka = dateKeyById.get(a.id) || a.extractedDate;
    const kb = dateKeyById.get(b.id) || b.extractedDate;
    const dc = ka.localeCompare(kb);
    if (dc !== 0) return dc;
    return a.extractedAtIso.localeCompare(b.extractedAtIso);
  });

  const rows: SorterDailyHistoryRow[] = [];
  let prevAnalytics: ReturnType<typeof extractSorterAnalytics> | null = null;

  for (const snap of ordered) {
    const an = extractSorterAnalytics(snap, options);
    const effectiveIso = dateKeyById.get(snap.id) || snap.extractedDate;
    const prevSorterMap = new Map(
      (prevAnalytics?.bySorter || []).map((s) => [s.sorter, s])
    );

    const sorterNames = Array.from(
      new Set([
        ...an.bySorter.map((s) => s.sorter),
        ...(prevAnalytics ? prevAnalytics.bySorter.map((s) => s.sorter) : []),
      ])
    ).sort(sortSorters);

    const sorterDeltas: SorterDailyHistorySorterDelta[] = sorterNames.map((name) => {
      const curr = an.bySorter.find((s) => s.sorter === name);
      const prev = prevSorterMap.get(name);
      const currDiff = curr?.diff ?? 0;
      const prevDiff = prev?.diff ?? 0;
      const currVal = curr?.totalValue ?? 0;
      const prevVal = prev?.totalValue ?? 0;
      return {
        sorter: name,
        prevDiff,
        currDiff,
        deltaDiff: currDiff - prevDiff,
        prevValue: prevVal,
        currValue: currVal,
        deltaValue: currVal - prevVal,
      };
    });

    rows.push({
      snapshot: snap,
      dateKey: effectiveIso,
      dateLabel: formatIsoToFullPt(effectiveIso),
      shortDate: formatIsoToShortPt(effectiveIso),
      totalF: an.geral.totalF,
      totalG: an.geral.totalG,
      diff: an.geral.diff,
      totalValue: an.geral.totalValue,
      adjustableDiff: an.geral.adjustableOver7d.diff,
      adjustableValue: an.geral.adjustableOver7d.totalValue,
      decision48hDiff: an.geral.decision48h.diff,
      critical7dDiff: an.geral.critical7d.diff,
      prevDiff: prevAnalytics ? prevAnalytics.geral.diff : null,
      prevValue: prevAnalytics ? prevAnalytics.geral.totalValue : null,
      deltaDiff: prevAnalytics ? an.geral.diff - prevAnalytics.geral.diff : null,
      deltaValue: prevAnalytics ? an.geral.totalValue - prevAnalytics.geral.totalValue : null,
      deltaAdjustableDiff: prevAnalytics
        ? an.geral.adjustableOver7d.diff - prevAnalytics.geral.adjustableOver7d.diff
        : null,
      sorterDeltas,
    });

    prevAnalytics = an;
  }

  const first = rows[0];
  const last = rows[rows.length - 1];
  const periodSummary =
    rows.length >= 2 && first && last
      ? {
          firstDateLabel: first.dateLabel,
          lastDateLabel: last.dateLabel,
          firstDiff: first.diff,
          lastDiff: last.diff,
          netDeltaDiff: last.diff - first.diff,
          firstValue: first.totalValue,
          lastValue: last.totalValue,
          netDeltaValue: last.totalValue - first.totalValue,
        }
      : null;

  return { rows, periodSummary };
}

export function computeSorterComparison(
  beforeSnap: SorterSavedSnapshot,
  afterSnap: SorterSavedSnapshot,
  options?: { sorterFilter?: string; selectedDateKeys?: string[] }
): SorterComparisonResult {
  const beforeAn = extractSorterAnalytics(beforeSnap, options);
  const afterAn = extractSorterAnalytics(afterSnap, options);

  const sorterNames = Array.from(
    new Set([
      ...beforeAn.bySorter.map((s) => s.sorter),
      ...afterAn.bySorter.map((s) => s.sorter),
    ])
  ).sort(sortSorters);

  const bySorter: SorterCompareSorterRow[] = sorterNames.map((sorter) => {
    const b = beforeAn.bySorter.find((x) => x.sorter === sorter);
    const a = afterAn.bySorter.find((x) => x.sorter === sorter);
    const beforeF = b?.totalF ?? 0;
    const beforeG = b?.totalG ?? 0;
    const beforeDiff = b?.diff ?? 0;
    const beforeValue = b?.totalValue ?? 0;
    const beforeAdj = b?.adjustableOver7d.diff ?? 0;

    const afterF = a?.totalF ?? 0;
    const afterG = a?.totalG ?? 0;
    const afterDiff = a?.diff ?? 0;
    const afterValue = a?.totalValue ?? 0;
    const afterAdj = a?.adjustableOver7d.diff ?? 0;

    return {
      sorter,
      beforeF,
      beforeG,
      beforeDiff,
      beforeValue,
      afterF,
      afterG,
      afterDiff,
      afterValue,
      deltaDiff: afterDiff - beforeDiff,
      deltaValue: afterValue - beforeValue,
      beforeAdjustableDiff: beforeAdj,
      afterAdjustableDiff: afterAdj,
      deltaAdjustableDiff: afterAdj - beforeAdj,
    };
  });

  const beforeGroupMap = new Map(beforeAn.bySetor.map((g) => [g.setor, g]));
  const afterGroupMap = new Map(afterAn.bySetor.map((g) => [g.setor, g]));
  const groupNames = Array.from(
    new Set([...beforeGroupMap.keys(), ...afterGroupMap.keys()])
  );

  const byGroup: SorterCompareGroupRow[] = groupNames.map((setor) => {
    const bGrp = beforeGroupMap.get(setor);
    const aGrp = afterGroupMap.get(setor);

    const bSubMap = new Map((bGrp?.subgroups || []).map((s) => [s.estilo, s]));
    const aSubMap = new Map((aGrp?.subgroups || []).map((s) => [s.estilo, s]));
    const subNames = Array.from(new Set([...bSubMap.keys(), ...aSubMap.keys()]));

    const subgroups: SorterCompareSubgroupRow[] = subNames
      .map((estilo) => {
        const bs = bSubMap.get(estilo);
        const as = aSubMap.get(estilo);
        const beforeF = bs?.totalF ?? 0;
        const beforeG = bs?.totalG ?? 0;
        const beforeDiff = bs?.diff ?? 0;
        const beforeValue = bs?.totalValue ?? 0;
        const beforeAdj = bs?.adjustableOver7d.diff ?? 0;
        const afterF = as?.totalF ?? 0;
        const afterG = as?.totalG ?? 0;
        const afterDiff = as?.diff ?? 0;
        const afterValue = as?.totalValue ?? 0;
        const afterAdj = as?.adjustableOver7d.diff ?? 0;
        return {
          estilo,
          beforeF,
          beforeG,
          beforeDiff,
          beforeValue,
          afterF,
          afterG,
          afterDiff,
          afterValue,
          deltaDiff: afterDiff - beforeDiff,
          deltaValue: afterValue - beforeValue,
          beforeAdjustableDiff: beforeAdj,
          afterAdjustableDiff: afterAdj,
          deltaAdjustableDiff: afterAdj - beforeAdj,
        };
      })
      .sort(
        (x, y) =>
          Math.abs(y.deltaValue) +
          Math.abs(y.afterValue) -
          (Math.abs(x.deltaValue) + Math.abs(x.afterValue))
      );

    const beforeF = bGrp?.totalF ?? 0;
    const beforeG = bGrp?.totalG ?? 0;
    const beforeDiff = bGrp?.diff ?? 0;
    const beforeValue = bGrp?.totalValue ?? 0;
    const beforeAdj = bGrp?.adjustableOver7d.diff ?? 0;
    const afterF = aGrp?.totalF ?? 0;
    const afterG = aGrp?.totalG ?? 0;
    const afterDiff = aGrp?.diff ?? 0;
    const afterValue = aGrp?.totalValue ?? 0;
    const afterAdj = aGrp?.adjustableOver7d.diff ?? 0;

    return {
      setor,
      beforeF,
      beforeG,
      beforeDiff,
      beforeValue,
      afterF,
      afterG,
      afterDiff,
      afterValue,
      deltaDiff: afterDiff - beforeDiff,
      deltaValue: afterValue - beforeValue,
      beforeAdjustableDiff: beforeAdj,
      afterAdjustableDiff: afterAdj,
      deltaAdjustableDiff: afterAdj - beforeAdj,
      subgroups,
    };
  });

  byGroup.sort(
    (x, y) =>
      Math.abs(y.deltaValue) +
      Math.abs(y.afterValue) -
      (Math.abs(x.deltaValue) + Math.abs(x.afterValue))
  );

  return {
    beforeLabel: formatIsoToFullPt(getEffectiveSorterDateIso(beforeSnap)),
    afterLabel: formatIsoToFullPt(getEffectiveSorterDateIso(afterSnap)),
    totals: {
      beforeF: beforeAn.geral.totalF,
      beforeG: beforeAn.geral.totalG,
      beforeDiff: beforeAn.geral.diff,
      beforeValue: beforeAn.geral.totalValue,
      beforeAdjustableDiff: beforeAn.geral.adjustableOver7d.diff,
      afterF: afterAn.geral.totalF,
      afterG: afterAn.geral.totalG,
      afterDiff: afterAn.geral.diff,
      afterValue: afterAn.geral.totalValue,
      afterAdjustableDiff: afterAn.geral.adjustableOver7d.diff,
      deltaF: afterAn.geral.totalF - beforeAn.geral.totalF,
      deltaG: afterAn.geral.totalG - beforeAn.geral.totalG,
      deltaDiff: afterAn.geral.diff - beforeAn.geral.diff,
      deltaValue: afterAn.geral.totalValue - beforeAn.geral.totalValue,
      deltaAdjustableDiff:
        afterAn.geral.adjustableOver7d.diff - beforeAn.geral.adjustableOver7d.diff,
    },
    bySorter,
    byGroup,
  };
}

