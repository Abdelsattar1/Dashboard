import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Check, ChevronDown, RotateCcw } from 'lucide-react';
import {
  encodeSectorFilter,
  formatSectorFilterSummary,
  parseSectorFilter,
} from '../utils/sector-filter';

interface SectorMultiSelectProps {
  options: string[];
  value: string;
  onChange: (next: string) => void;
  allLabel?: string;
  allowUnlinked?: boolean;
  unlinkedLabel?: string;
  compact?: boolean;
  fullWidth?: boolean;
  className?: string;
  ariaLabel?: string;
}

export const SectorMultiSelect: React.FC<SectorMultiSelectProps> = ({
  options,
  value,
  onChange,
  allLabel = 'جميع القطاعات (الكل)',
  allowUnlinked = false,
  unlinkedLabel = 'سجلات غير مرتبطة بقطاع',
  compact = false,
  fullWidth = false,
  className = '',
  ariaLabel = 'القطاع',
}) => {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement | null>(null);

  const parsed = useMemo(() => parseSectorFilter(value), [value]);

  const normalizedOptions = useMemo(() => {
    const seen = new Set<string>();
    const out: string[] = [];
    for (const opt of options) {
      const clean = String(opt || '').trim();
      if (!clean || clean === 'ALL' || clean === 'UNLINKED' || seen.has(clean)) continue;
      seen.add(clean);
      out.push(clean);
    }
    for (const sel of parsed.sectors) {
      if (!seen.has(sel)) {
        seen.add(sel);
        out.push(sel);
      }
    }
    return out;
  }, [options, parsed.sectors]);

  useEffect(() => {
    if (!open) return;
    const handlePointerDown = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setOpen(false);
      }
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [open]);

  const selectedSet = useMemo(() => new Set(parsed.sectors), [parsed.sectors]);

  const summaryLabel = useMemo(
    () =>
      formatSectorFilterSummary(value, {
        allLabel,
        unlinkedLabel,
        separator: ' + ',
        maxInline: 2,
      }),
    [value, allLabel, unlinkedLabel]
  );

  const fullTitle = useMemo(
    () =>
      formatSectorFilterSummary(value, {
        allLabel,
        unlinkedLabel,
        separator: '، ',
      }),
    [value, allLabel, unlinkedLabel]
  );

  const toggleSector = (sector: string) => {
    const base = parsed.mode === 'MULTI' ? parsed.sectors : [];
    const exists = base.includes(sector);
    const nextRaw = exists ? base.filter((s) => s !== sector) : [...base, sector];
    if (nextRaw.length === 0) {
      onChange('ALL');
      return;
    }
    // Preserve option order for predictable encoding
    const ordered = normalizedOptions.filter((opt) => nextRaw.includes(opt));
    const extras = nextRaw.filter((s) => !normalizedOptions.includes(s));
    onChange(encodeSectorFilter([...ordered, ...extras]));
  };

  const selectAll = () => {
    onChange('ALL');
    setOpen(false);
  };

  const selectUnlinked = () => {
    onChange('UNLINKED');
    setOpen(false);
  };

  const isFiltered = parsed.mode !== 'ALL';

  return (
    <div
      ref={containerRef}
      className={`relative ${fullWidth ? 'w-full' : 'inline-block'} ${className}`}
    >
      <button
        type="button"
        aria-label={ariaLabel}
        aria-haspopup="listbox"
        aria-expanded={open}
        title={fullTitle}
        onClick={() => setOpen((prev) => !prev)}
        className={`inline-flex items-center justify-between gap-2 text-xs border rounded-lg transition-colors cursor-pointer focus:outline-none focus:ring-2 focus:ring-teal-600 ${
          fullWidth ? 'w-full px-3 py-2' : compact ? 'px-3 py-1.5 min-w-[170px] max-w-[290px]' : 'px-3 py-1.5 min-w-[190px] max-w-[310px]'
        } ${
          isFiltered
            ? 'border-teal-600 bg-teal-50/60 text-teal-900 font-semibold'
            : 'border-slate-300 bg-white text-slate-700 hover:border-slate-400'
        }`}
      >
        <span className="truncate text-right">{summaryLabel}</span>
        <span className="inline-flex items-center gap-1 shrink-0">
          {parsed.mode === 'MULTI' && parsed.sectors.length > 1 && (
            <span className="px-1.5 py-0.5 text-[10px] font-bold font-num rounded bg-teal-700 text-white leading-none">
              {parsed.sectors.length}
            </span>
          )}
          <ChevronDown
            className={`w-3.5 h-3.5 text-slate-400 transition-transform ${open ? 'rotate-180' : ''}`}
          />
        </span>
      </button>

      {open && (
        <div
          role="listbox"
          aria-multiselectable="true"
          className="absolute right-0 mt-1.5 w-72 bg-white border border-slate-200 rounded-xl shadow-lg z-40 overflow-hidden"
        >
          <div className="px-3 py-2 border-b border-slate-100 bg-slate-50 flex items-center justify-between gap-2">
            <span className="text-[11px] font-semibold text-slate-600">
              {parsed.mode === 'MULTI'
                ? `تم تحديد ${parsed.sectors.length} ${parsed.sectors.length === 1 ? 'قطاع' : 'قطاعات'}`
                : parsed.mode === 'UNLINKED'
                  ? unlinkedLabel
                  : 'تصفية متعددة بالقطاعات'}
            </span>
            {isFiltered && (
              <button
                type="button"
                onClick={selectAll}
                className="inline-flex items-center gap-1 text-[11px] font-semibold text-teal-700 hover:text-teal-900 cursor-pointer"
              >
                <RotateCcw className="w-3 h-3" />
                <span>مسح التحديد</span>
              </button>
            )}
          </div>

          <div className="max-h-64 overflow-y-auto divide-y divide-slate-100">
            <button
              type="button"
              onClick={selectAll}
              className={`w-full px-3 py-2 text-right text-xs flex items-center justify-between gap-2 hover:bg-slate-50 cursor-pointer ${
                parsed.mode === 'ALL' ? 'bg-teal-50/70 text-teal-900 font-semibold' : 'text-slate-700'
              }`}
            >
              <span>{allLabel}</span>
              {parsed.mode === 'ALL' && <Check className="w-3.5 h-3.5 text-teal-700 shrink-0" />}
            </button>

            {normalizedOptions.map((sec) => {
              const checked = selectedSet.has(sec);
              return (
                <label
                  key={sec}
                  className={`w-full px-3 py-2 text-right text-xs flex items-center justify-between gap-2 hover:bg-slate-50 cursor-pointer select-none ${
                    checked ? 'bg-teal-50/50 text-teal-950 font-semibold' : 'text-slate-700'
                  }`}
                >
                  <span className="inline-flex items-center gap-2 min-w-0">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleSector(sec)}
                      className="rounded border-slate-300 text-teal-700 focus:ring-teal-600 cursor-pointer shrink-0"
                    />
                    <span className="truncate">{sec}</span>
                  </span>
                  {checked && <Check className="w-3.5 h-3.5 text-teal-700 shrink-0" />}
                </label>
              );
            })}

            {allowUnlinked && (
              <button
                type="button"
                onClick={selectUnlinked}
                className={`w-full px-3 py-2 text-right text-xs flex items-center justify-between gap-2 hover:bg-slate-50 cursor-pointer ${
                  parsed.mode === 'UNLINKED' ? 'bg-amber-50 text-amber-900 font-semibold' : 'text-slate-600'
                }`}
              >
                <span>{unlinkedLabel}</span>
                {parsed.mode === 'UNLINKED' && <Check className="w-3.5 h-3.5 text-amber-700 shrink-0" />}
              </button>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
