import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Calendar, ChevronDown, ChevronLeft, ChevronRight, X } from 'lucide-react';
import { extractDateParts } from '../utils/excelParser';

export interface AvailableDateOption {
  key: string;
  label: string;
  sortValue: number;
  isCalendarDate: boolean;
}

interface DateMultiPickerProps {
  availableDays: AvailableDateOption[];
  selectedDateKeys: string[];
  onChange: (nextKeys: string[]) => void;
  accentHex?: string;
  mode?: 'multiple' | 'single';
  align?: 'left' | 'right';
  prefixLabel?: string;
  allLabel?: string;
  allowClear?: boolean;
}

// Monday-first weekdays so every calendar row maps 1:1 to a real ISO week (e.g. Sem 48)
const WEEKDAYS = [
  { id: 'mon', label: 'S' },
  { id: 'tue', label: 'T' },
  { id: 'wed', label: 'Q' },
  { id: 'thu', label: 'Q' },
  { id: 'fri', label: 'S' },
  { id: 'sat', label: 'S' },
  { id: 'sun', label: 'D' },
] as const;

const MONTH_NAMES_PT: Record<number, string> = {
  0: 'Janeiro',
  1: 'Fevereiro',
  2: 'Março',
  3: 'Abril',
  4: 'Maio',
  5: 'Junho',
  6: 'Julho',
  7: 'Agosto',
  8: 'Setembro',
  9: 'Outubro',
  10: 'Novembro',
  11: 'Dezembro',
};

const MONTH_SHORT_PT: Record<number, string> = {
  0: 'Jan',
  1: 'Fev',
  2: 'Mar',
  3: 'Abr',
  4: 'Mai',
  5: 'Jun',
  6: 'Jul',
  7: 'Ago',
  8: 'Set',
  9: 'Out',
  10: 'Nov',
  11: 'Dez',
};

function getIsoWeekNumber(year: number, monthIdx: number, day: number): number {
  const d = new Date(Date.UTC(year, monthIdx, day));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil(((d.getTime() - yearStart.getTime()) / 86400000 + 1) / 7);
}

interface CalendarCell {
  day: number;
  key: string;
  available: boolean;
}

interface CalendarWeekRow {
  weekNumber: number;
  cells: (CalendarCell | null)[];
  availableKeys: string[];
}

export const DateMultiPicker: React.FC<DateMultiPickerProps> = ({
  availableDays,
  selectedDateKeys,
  onChange,
  accentHex = '#3B82F6',
  mode = 'multiple',
  align = 'left',
  prefixLabel,
  allLabel = 'Todas as datas',
  allowClear = true,
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const [isOpen, setIsOpen] = useState(false);

  const availableByKey = useMemo(() => {
    const map = new Map<string, AvailableDateOption>();
    for (const d of availableDays) map.set(d.key, d);
    return map;
  }, [availableDays]);

  const availableMonths = useMemo(() => {
    const set = new Map<string, { year: number; monthIdx: number; label: string }>();
    for (const d of availableDays) {
      const p = extractDateParts(d.key, d.label);
      if (p.year && p.month) {
        const y = Number(p.year);
        const mIdx = Number(p.month) - 1;
        const k = `${y}-${String(mIdx + 1).padStart(2, '0')}`;
        if (!set.has(k)) {
          set.set(k, {
            year: y,
            monthIdx: mIdx,
            label: `${MONTH_SHORT_PT[mIdx]}/${String(y).slice(-2)}`,
          });
        }
      }
    }
    return Array.from(set.values()).sort((a, b) =>
      a.year !== b.year ? a.year - b.year : a.monthIdx - b.monthIdx
    );
  }, [availableDays]);

  const nonCalendarDays = useMemo(
    () => availableDays.filter((d) => !extractDateParts(d.key, d.label).year),
    [availableDays]
  );

  // Focus month of currently selected date or latest available month
  const defaultMonth = useMemo(() => {
    const lastSelected = selectedDateKeys[selectedDateKeys.length - 1];
    if (lastSelected) {
      const opt = availableByKey.get(lastSelected);
      const p = extractDateParts(lastSelected, opt?.label || lastSelected);
      if (p.year && p.month) {
        return { year: Number(p.year), monthIdx: Number(p.month) - 1 };
      }
    }
    const lastMonth = availableMonths[availableMonths.length - 1];
    if (lastMonth) {
      return { year: lastMonth.year, monthIdx: lastMonth.monthIdx };
    }
    const now = new Date();
    return { year: now.getFullYear(), monthIdx: now.getMonth() };
  }, [availableMonths, availableByKey, selectedDateKeys]);

  const defaultMonthKey = `${defaultMonth.year}-${defaultMonth.monthIdx}`;
  const [monthNav, setMonthNav] = useState<{
    baseKey: string;
    year: number;
    monthIdx: number;
  }>(() => ({
    baseKey: defaultMonthKey,
    year: defaultMonth.year,
    monthIdx: defaultMonth.monthIdx,
  }));

  const viewYear = monthNav.baseKey === defaultMonthKey ? monthNav.year : defaultMonth.year;
  const viewMonthIdx =
    monthNav.baseKey === defaultMonthKey ? monthNav.monthIdx : defaultMonth.monthIdx;

  // Close popover on outside click or Escape
  useEffect(() => {
    if (!isOpen) return;
    const handlePointerDown = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setIsOpen(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsOpen(false);
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [isOpen]);

  const selectedSet = useMemo(() => new Set(selectedDateKeys), [selectedDateKeys]);

  const sortKeysChronologically = (keys: string[]) => {
    const orderMap = new Map<string, number>();
    availableDays.forEach((d, idx) => orderMap.set(d.key, idx));
    return [...keys].sort((a, b) => {
      const ia = orderMap.get(a);
      const ib = orderMap.get(b);
      if (ia !== undefined && ib !== undefined) return ia - ib;
      return a.localeCompare(b);
    });
  };

  const toggleDateKey = (key: string) => {
    if (mode === 'single') {
      if (selectedSet.has(key) && allowClear) {
        onChange([]);
      } else {
        onChange([key]);
      }
      setIsOpen(false);
      return;
    }

    if (selectedSet.has(key)) {
      onChange(selectedDateKeys.filter((k) => k !== key));
    } else {
      onChange(sortKeysChronologically([...selectedDateKeys, key]));
    }
  };

  const toggleWeekKeys = (weekKeys: string[]) => {
    if (mode !== 'multiple' || weekKeys.length === 0) return;
    const allSelected = weekKeys.every((k) => selectedSet.has(k));
    if (allSelected) {
      onChange(selectedDateKeys.filter((k) => !weekKeys.includes(k)));
    } else {
      const merged = Array.from(new Set([...selectedDateKeys, ...weekKeys]));
      onChange(sortKeysChronologically(merged));
    }
  };

  const handlePrevMonth = () => {
    if (viewMonthIdx === 0) {
      setMonthNav({ baseKey: defaultMonthKey, year: viewYear - 1, monthIdx: 11 });
    } else {
      setMonthNav({ baseKey: defaultMonthKey, year: viewYear, monthIdx: viewMonthIdx - 1 });
    }
  };

  const handleNextMonth = () => {
    if (viewMonthIdx === 11) {
      setMonthNav({ baseKey: defaultMonthKey, year: viewYear + 1, monthIdx: 0 });
    } else {
      setMonthNav({ baseKey: defaultMonthKey, year: viewYear, monthIdx: viewMonthIdx + 1 });
    }
  };

  const calendarWeeks = useMemo<CalendarWeekRow[]>(() => {
    const jsFirstDay = new Date(Date.UTC(viewYear, viewMonthIdx, 1)).getUTCDay();
    const firstMondayOffset = jsFirstDay === 0 ? 6 : jsFirstDay - 1; // Mon=0 .. Sun=6
    const daysInMonth = new Date(Date.UTC(viewYear, viewMonthIdx + 1, 0)).getUTCDate();
    const mm = String(viewMonthIdx + 1).padStart(2, '0');

    const flatCells: (CalendarCell | null)[] = [];
    for (let i = 0; i < firstMondayOffset; i++) {
      flatCells.push(null);
    }
    for (let d = 1; d <= daysInMonth; d++) {
      const dd = String(d).padStart(2, '0');
      const key = `${viewYear}-${mm}-${dd}`;
      flatCells.push({
        day: d,
        key,
        available: availableByKey.has(key),
      });
    }
    while (flatCells.length % 7 !== 0) {
      flatCells.push(null);
    }

    const weeks: CalendarWeekRow[] = [];
    for (let i = 0; i < flatCells.length; i += 7) {
      const slice = flatCells.slice(i, i + 7);
      const firstRealCell = slice.find((c): c is CalendarCell => c !== null);
      const weekNumber = firstRealCell
        ? getIsoWeekNumber(viewYear, viewMonthIdx, firstRealCell.day)
        : 0;
      const availableKeys = slice
        .filter((c): c is CalendarCell => Boolean(c && c.available))
        .map((c) => c.key);
      weeks.push({ weekNumber, cells: slice, availableKeys });
    }
    return weeks;
  }, [viewYear, viewMonthIdx, availableByKey]);

  const currentMonthAvailableKeys = useMemo(
    () => calendarWeeks.flatMap((w) => w.availableKeys),
    [calendarWeeks]
  );

  const selectWholeMonth = () => {
    if (currentMonthAvailableKeys.length === 0) return;
    const allAlreadySelected = currentMonthAvailableKeys.every((k) => selectedSet.has(k));
    if (allAlreadySelected) {
      onChange(selectedDateKeys.filter((k) => !currentMonthAvailableKeys.includes(k)));
    } else {
      const merged = Array.from(new Set([...selectedDateKeys, ...currentMonthAvailableKeys]));
      onChange(sortKeysChronologically(merged));
    }
  };

  const selectLast7 = () => {
    const last7 = availableDays.slice(-7).map((d) => d.key);
    onChange(last7);
  };

  const buttonSummary = useMemo(() => {
    if (selectedDateKeys.length === 0) return allLabel;
    const k0 = selectedDateKeys[0];
    if (selectedDateKeys.length === 1 && k0) {
      const raw = availableByKey.get(k0)?.label || k0;
      return mode === 'single' ? raw.slice(0, 5) : raw.slice(0, 10);
    }
    const k1 = selectedDateKeys[1];
    if (selectedDateKeys.length === 2 && k0 && k1) {
      const l1 = (availableByKey.get(k0)?.label || k0).slice(0, 5);
      const l2 = (availableByKey.get(k1)?.label || k1).slice(0, 5);
      return `${l1}, ${l2}`;
    }
    return `${selectedDateKeys.length} datas`;
  }, [selectedDateKeys, availableByKey, allLabel, mode]);

  const isActive = allowClear && selectedDateKeys.length > 0;

  return (
    <div ref={containerRef} className="relative inline-block">
      <div
        className={`inline-flex h-6 items-center rounded-full border transition-colors ${
          isActive
            ? 'border-white/25 bg-white/[0.08]'
            : 'border-white/[0.08] bg-[#0B0D11]/75 hover:border-white/20'
        }`}
      >
        <button
          type="button"
          onClick={() => setIsOpen((o) => !o)}
          className="inline-flex h-full items-center gap-1.5 px-2.5 font-mono text-[10px] text-slate-300 focus:outline-none whitespace-nowrap"
          aria-expanded={isOpen}
          aria-label="Selecionar datas no calendário"
        >
          <Calendar
            className="h-2.5 w-2.5 shrink-0 opacity-80"
            style={{ color: isActive ? accentHex : undefined }}
          />
          {prefixLabel && <span className="text-slate-500">{prefixLabel}</span>}
          <span
            className={
              isActive ? 'font-semibold text-white tabular-nums' : 'text-slate-200 tabular-nums'
            }
          >
            {buttonSummary}
          </span>
          <ChevronDown
            className={`h-2.5 w-2.5 text-slate-500 transition-transform ${
              isOpen ? 'rotate-180' : ''
            }`}
          />
        </button>

        {isActive && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              onChange([]);
              setIsOpen(false);
            }}
            title="Limpar data"
            className="mr-1 rounded-full p-0.5 text-slate-400 hover:bg-white/10 hover:text-white"
          >
            <X className="h-2.5 w-2.5" />
          </button>
        )}
      </div>

      {isOpen && (
        <div
          className={`absolute top-full z-50 mt-1.5 w-[276px] rounded-xl border border-white/[0.1] bg-[#0B0E14]/95 p-3 shadow-[0_14px_38px_rgba(0,0,0,0.65)] backdrop-blur-xl ${
            align === 'right' ? 'right-0' : 'left-0'
          }`}
        >
          {/* Quick month shortcuts when >1 month exists */}
          {availableMonths.length > 1 && (
            <div className="mb-2 flex flex-wrap gap-1 border-b border-white/[0.06] pb-2">
              {availableMonths.map((m) => {
                const isViewing = m.year === viewYear && m.monthIdx === viewMonthIdx;
                return (
                  <button
                    key={`${m.year}-${m.monthIdx}`}
                    type="button"
                    onClick={() => {
                      setMonthNav({
                        baseKey: defaultMonthKey,
                        year: m.year,
                        monthIdx: m.monthIdx,
                      });
                    }}
                    className={`rounded px-1.5 py-0.5 font-mono text-[9.5px] transition-colors ${
                      isViewing
                        ? 'bg-white/15 font-semibold text-white'
                        : 'text-slate-400 hover:bg-white/[0.06] hover:text-slate-200'
                    }`}
                  >
                    {m.label}
                  </button>
                );
              })}
            </div>
          )}

          {/* Month & Year Header */}
          <div className="flex items-center justify-between">
            <button
              type="button"
              onClick={handlePrevMonth}
              aria-label="Mês anterior"
              className="flex h-6 w-6 items-center justify-center rounded-md text-slate-400 hover:bg-white/[0.08] hover:text-white"
            >
              <ChevronLeft className="h-3.5 w-3.5" />
            </button>

            <div className="font-mono text-[11px] font-semibold tracking-wide text-white">
              {MONTH_NAMES_PT[viewMonthIdx]} {viewYear}
            </div>

            <button
              type="button"
              onClick={handleNextMonth}
              aria-label="Próximo mês"
              className="flex h-6 w-6 items-center justify-center rounded-md text-slate-400 hover:bg-white/[0.08] hover:text-white"
            >
              <ChevronRight className="h-3.5 w-3.5" />
            </button>
          </div>

          {/* Weekday Labels with Real ISO Week Column */}
          <div className="mt-2 grid grid-cols-[26px_repeat(7,minmax(0,1fr))] gap-0.5 text-center">
            <div className="py-0.5 font-mono text-[9px] text-slate-600">Sem</div>
            {WEEKDAYS.map((w) => (
              <div key={w.id} className="py-0.5 font-mono text-[9.5px] text-slate-500">
                {w.label}
              </div>
            ))}
          </div>

          {/* Calendar Week Rows + Days */}
          <div className="mt-0.5 space-y-0.5">
            {calendarWeeks.map((week, wIdx) => {
              const weekAllSelected =
                week.availableKeys.length > 0 &&
                week.availableKeys.every((k) => selectedSet.has(k));
              return (
                <div
                  key={`wk-${week.weekNumber}-${wIdx}`}
                  className="grid grid-cols-[26px_repeat(7,minmax(0,1fr))] items-center gap-0.5"
                >
                  <button
                    type="button"
                    disabled={mode !== 'multiple' || week.availableKeys.length === 0}
                    onClick={() => toggleWeekKeys(week.availableKeys)}
                    title={
                      mode === 'multiple' && week.availableKeys.length > 0
                        ? `Selecionar Semana ${week.weekNumber}`
                        : `Semana ${week.weekNumber}`
                    }
                    className={`flex h-7 items-center justify-center border-r border-white/[0.06] pr-0.5 font-mono text-[9px] tabular-nums transition-colors ${
                      mode === 'multiple' && week.availableKeys.length > 0
                        ? weekAllSelected
                          ? 'font-semibold text-white'
                          : 'text-slate-500 hover:text-slate-200 cursor-pointer'
                        : 'text-slate-600 cursor-default'
                    }`}
                  >
                    S{String(week.weekNumber).padStart(2, '0')}
                  </button>

                  {week.cells.map((cell, idx) => {
                    if (!cell) {
                      return <div key={`empty-${wIdx}-${idx}`} className="h-7" />;
                    }
                    const isSelected = selectedSet.has(cell.key);
                    return (
                      <button
                        key={cell.key}
                        type="button"
                        disabled={!cell.available}
                        onClick={() => toggleDateKey(cell.key)}
                        className={`relative flex h-7 flex-col items-center justify-center rounded-md font-mono text-[11px] transition-colors tabular-nums ${
                          !cell.available
                            ? 'cursor-not-allowed text-slate-700/80'
                            : isSelected
                              ? 'font-semibold text-[#11151C]'
                              : 'text-slate-200 hover:bg-white/[0.08]'
                        }`}
                        style={isSelected ? { backgroundColor: accentHex } : undefined}
                      >
                        <span className="leading-none">{cell.day}</span>
                        {cell.available && !isSelected && (
                          <span
                            className="mt-0.5 h-1 w-1 rounded-full opacity-80"
                            style={{ backgroundColor: accentHex }}
                          />
                        )}
                      </button>
                    );
                  })}
                </div>
              );
            })}
          </div>

          {nonCalendarDays.length > 0 && (
            <div className="mt-2 border-t border-white/[0.06] pt-2">
              <div className="mb-1 font-mono text-[9px] tracking-wider text-slate-500">OUTROS</div>
              <div className="flex flex-wrap gap-1 max-h-16 overflow-y-auto">
                {nonCalendarDays.map((d) => {
                  const isSelected = selectedSet.has(d.key);
                  return (
                    <button
                      key={d.key}
                      type="button"
                      onClick={() => toggleDateKey(d.key)}
                      className={`rounded px-1.5 py-0.5 font-mono text-[9.5px] ${
                        isSelected ? 'text-[#11151C] font-semibold' : 'bg-white/[0.05] text-slate-300'
                      }`}
                      style={isSelected ? { backgroundColor: accentHex } : undefined}
                    >
                      {d.label}
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Footer Quick Actions */}
          {(mode === 'multiple' || (allowClear && selectedDateKeys.length > 0)) && (
            <div className="mt-2 flex items-center justify-between gap-1 border-t border-white/[0.06] pt-2">
              {mode === 'multiple' ? (
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    onClick={selectWholeMonth}
                    disabled={currentMonthAvailableKeys.length === 0}
                    className="rounded px-1.5 py-0.5 font-mono text-[9.5px] text-slate-300 hover:bg-white/[0.08] disabled:opacity-40"
                  >
                    Mês
                  </button>
                  <button
                    type="button"
                    onClick={selectLast7}
                    disabled={availableDays.length === 0}
                    className="rounded px-1.5 py-0.5 font-mono text-[9.5px] text-slate-300 hover:bg-white/[0.08] disabled:opacity-40"
                  >
                    7 dias
                  </button>
                </div>
              ) : (
                <span className="font-mono text-[9.5px] text-slate-500">Escolha um dia</span>
              )}

              {allowClear && (
                <button
                  type="button"
                  onClick={() => {
                    onChange([]);
                    if (mode === 'single') setIsOpen(false);
                  }}
                  className="rounded px-1.5 py-0.5 font-mono text-[9.5px] text-slate-400 hover:bg-white/[0.08] hover:text-white"
                >
                  {mode === 'single' ? 'Todas' : 'Limpar'}
                </button>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
