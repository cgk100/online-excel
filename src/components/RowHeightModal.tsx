import React, { useEffect, useMemo, useRef, useState } from 'react';
import { MoveVertical, RotateCcw, X } from 'lucide-react';
import { DEFAULT_ROW_HEIGHT } from '../engine/seed';

interface RowHeightModalProps {
  open: boolean;
  rows: number[];
  currentHeights: number[];
  onApply: (heightPx: number) => void;
  onClose: () => void;
}

const MIN_ROW_HEIGHT = 22;
const MAX_ROW_HEIGHT = 360;

const PRESETS = [
  { label: '紧凑', value: 24 },
  { label: '标准', value: DEFAULT_ROW_HEIGHT },
  { label: '舒适', value: 44 },
  { label: '宽松', value: 64 },
  { label: '超大', value: 96 },
];

export const RowHeightModal: React.FC<RowHeightModalProps> = ({
  open,
  rows,
  currentHeights,
  onApply,
  onClose,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);

  const initialHeight = useMemo(() => {
    if (currentHeights.length === 0) return DEFAULT_ROW_HEIGHT;
    return Math.round(currentHeights[0]);
  }, [currentHeights]);

  const hasMixedHeights = useMemo(() => {
    if (currentHeights.length <= 1) return false;
    const first = Math.round(currentHeights[0]);
    return currentHeights.some((h) => Math.round(h) !== first);
  }, [currentHeights]);

  const [draft, setDraft] = useState<string>(String(initialHeight));
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    setDraft(String(initialHeight));
    setError(null);
    requestAnimationFrame(() => {
      inputRef.current?.focus();
      inputRef.current?.select();
    });
  }, [open, initialHeight]);

  useEffect(() => {
    if (!open) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [open, onClose]);

  if (!open || rows.length === 0) return null;

  const sortedRows = [...rows].sort((a, b) => a - b);
  const firstRowNum = sortedRows[0] + 1;
  const lastRowNum = sortedRows[sortedRows.length - 1] + 1;
  const isContiguous =
    sortedRows.length > 1 && lastRowNum - firstRowNum + 1 === sortedRows.length;
  const rangeLabel =
    sortedRows.length === 1
      ? `第 ${firstRowNum} 行`
      : isContiguous
      ? `第 ${firstRowNum}–${lastRowNum} 行 · 共 ${sortedRows.length} 行`
      : `已选 ${sortedRows.length} 行`;

  const parsed = Number(draft);
  const isValid = Number.isFinite(parsed) && parsed >= MIN_ROW_HEIGHT && parsed <= MAX_ROW_HEIGHT;

  const submitValue = (val: number) => {
    if (!Number.isFinite(val) || val < MIN_ROW_HEIGHT || val > MAX_ROW_HEIGHT) {
      setError(`请输入 ${MIN_ROW_HEIGHT} 到 ${MAX_ROW_HEIGHT} 之间的整数像素值`);
      return;
    }
    onApply(Math.round(val));
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/35 flex items-center justify-center p-4 select-none"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className="w-full max-w-sm bg-white border border-slate-200 rounded-xl shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-4 py-3 border-b border-slate-200 bg-slate-50/70 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <span className="w-6 h-6 rounded-md bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
              <MoveVertical className="w-3.5 h-3.5" />
            </span>
            <h3 className="text-sm font-semibold text-slate-900">设置行高</h3>
            <span className="px-1.5 py-0.5 text-[11px] font-mono-tabular font-medium bg-emerald-50 text-emerald-800 border border-emerald-200 rounded truncate">
              {rangeLabel}
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            data-tip="关闭行高设置 (Esc)"
            className="p-1 text-slate-400 hover:text-slate-700 hover:bg-slate-200/60 rounded cursor-pointer shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <form
          onSubmit={(e) => {
            e.preventDefault();
            submitValue(Number(draft));
          }}
          className="p-4 space-y-3.5"
        >
          <div>
            <div className="flex items-center justify-between mb-1.5">
              <label className="text-xs font-medium text-slate-700">行高（像素 px）</label>
              <span className="text-[11px] text-slate-400">
                {hasMixedHeights
                  ? '所选行当前高度不一致'
                  : `当前 ${initialHeight} px · 范围 ${MIN_ROW_HEIGHT}–${MAX_ROW_HEIGHT}`}
              </span>
            </div>
            <div className="relative flex items-center">
              <input
                ref={inputRef}
                type="number"
                min={MIN_ROW_HEIGHT}
                max={MAX_ROW_HEIGHT}
                step={1}
                value={draft}
                onChange={(e) => {
                  setDraft(e.target.value);
                  setError(null);
                }}
                className="w-full h-9 pl-3 pr-10 text-sm font-mono-tabular text-slate-900 bg-white border border-slate-300 rounded-md focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/15 outline-none"
              />
              <span className="absolute right-3 text-xs font-mono-tabular text-slate-400 pointer-events-none">
                px
              </span>
            </div>
            {error && <p className="mt-1.5 text-[11px] text-red-600">{error}</p>}
          </div>

          {/* Quick Presets */}
          <div>
            <div className="text-[11px] text-slate-500 mb-1.5">常用行高预设</div>
            <div className="grid grid-cols-5 gap-1.5">
              {PRESETS.map((preset) => {
                const active = isValid && Math.round(parsed) === preset.value;
                return (
                  <button
                    key={preset.value}
                    type="button"
                    onClick={() => {
                      setDraft(String(preset.value));
                      setError(null);
                    }}
                    data-tip={`设为 ${preset.label}行高 (${preset.value}px)`}
                    className={`py-1.5 px-1 rounded-md border text-center transition-colors cursor-pointer ${
                      active
                        ? 'bg-emerald-50 border-emerald-600 text-emerald-800 font-semibold'
                        : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    <div className="text-[11px] leading-tight">{preset.label}</div>
                    <div className="text-[10px] font-mono-tabular text-slate-400 mt-0.5">
                      {preset.value}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Footer */}
          <div className="pt-2 border-t border-slate-100 flex items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => submitValue(DEFAULT_ROW_HEIGHT)}
              data-tip={`恢复为默认行高 (${DEFAULT_ROW_HEIGHT}px)`}
              className="h-8 px-2.5 text-xs text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-md flex items-center gap-1 cursor-pointer"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>恢复默认</span>
            </button>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="h-8 px-3 text-xs font-medium text-slate-600 hover:bg-slate-100 rounded-md cursor-pointer"
              >
                取消
              </button>
              <button
                type="submit"
                className="h-8 px-4 text-xs font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded-md cursor-pointer"
              >
                应用行高
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
