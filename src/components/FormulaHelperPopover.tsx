import React from 'react';
import { MousePointerClick, Sigma, Sparkles } from 'lucide-react';
import type { SelectionRange } from '../types/spreadsheet';
import type {
  FormulaCursorContext,
  FormulaFunctionMeta,
  SuggestedFormulaRange,
} from '../engine/formulaCatalog';

interface FormulaHelperPopoverProps {
  context: FormulaCursorContext;
  activeIndex: number;
  left: number;
  top: number;
  canPickRange: boolean;
  suggestedRanges?: SuggestedFormulaRange[];
  onSelectFunction: (fn: FormulaFunctionMeta) => void;
  onHoverIndex: (idx: number) => void;
  onPickSuggestedRange?: (item: SuggestedFormulaRange) => void;
  onPreviewRange?: (range: SelectionRange | null) => void;
}

export const FormulaHelperPopover: React.FC<FormulaHelperPopoverProps> = ({
  context,
  activeIndex,
  left,
  top,
  canPickRange,
  suggestedRanges = [],
  onSelectFunction,
  onHoverIndex,
  onPickSuggestedRange,
  onPreviewRange,
}) => {
  if (!context) return null;

  if (context.kind === 'autocomplete') {
    const safeIdx = Math.max(0, Math.min(activeIndex, context.matches.length - 1));
    return (
      <div
        style={{ left: Math.max(4, left), top }}
        onMouseDown={(e) => {
          e.preventDefault();
          e.stopPropagation();
        }}
        className="absolute z-40 w-80 bg-white border border-slate-200 rounded-lg shadow-xl overflow-hidden text-xs select-none"
      >
        <div className="px-2.5 py-1.5 bg-slate-50 border-b border-slate-100 flex items-center justify-between text-[11px] text-slate-500">
          <span className="flex items-center gap-1 font-medium text-slate-700">
            <Sigma className="w-3 h-3 text-emerald-700" />
            <span>{context.prefix ? `匹配函数 (${context.matches.length})` : '常用函数'}</span>
          </span>
          <span className="text-[10px] text-slate-400">↑↓ 切换 · Tab/Enter 填入</span>
        </div>

        <div className="max-h-56 overflow-y-auto py-1">
          {context.matches.map((fn, idx) => {
            const selected = idx === safeIdx;
            return (
              <button
                key={fn.name}
                type="button"
                onMouseEnter={() => onHoverIndex(idx)}
                onClick={() => onSelectFunction(fn)}
                className={`w-full px-2.5 py-1.5 text-left flex items-start justify-between gap-2 transition-colors cursor-pointer ${
                  selected ? 'bg-emerald-50 text-emerald-950' : 'text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-1.5">
                    <span
                      className={`font-mono-tabular font-semibold text-xs ${
                        selected ? 'text-emerald-800' : 'text-slate-900'
                      }`}
                    >
                      {fn.name}
                    </span>
                    <span className="text-[11px] text-slate-500 truncate">{fn.label}</span>
                  </div>
                  <p className="text-[11px] text-slate-400 truncate mt-0.5">
                    {fn.description}
                  </p>
                </div>
                <span className="text-[10px] font-mono-tabular text-slate-400 shrink-0 mt-0.5">
                  {fn.zeroArgs ? '()' : '(...)'}
                </span>
              </button>
            );
          })}
        </div>
      </div>
    );
  }

  // Signature & Range-Pick Guide Mode
  const { fn, activeParamIndex } = context;
  const clampedParamIdx =
    fn.params.length > 0 ? Math.min(activeParamIndex, fn.params.length - 1) : -1;

  return (
    <div
      style={{ left: Math.max(4, left), top }}
      onMouseDown={(e) => {
        e.preventDefault();
        e.stopPropagation();
      }}
      className="absolute z-40 w-[340px] max-w-[calc(100vw-32px)] bg-white border border-slate-200 rounded-lg shadow-xl px-3 py-2 text-xs select-none"
    >
      <div className="flex items-center flex-wrap gap-0.5 font-mono-tabular text-[12px] text-slate-800">
        <span className="font-semibold text-emerald-800">{fn.name}(</span>
        {fn.params.length === 0 ? (
          <span className="text-slate-400 text-[11px]">无参数</span>
        ) : (
          fn.params.map((param, idx) => {
            const isCurrent = idx === clampedParamIdx;
            return (
              <React.Fragment key={`${param}-${idx}`}>
                {idx > 0 && <span className="text-slate-400 mr-0.5">,</span>}
                <span
                  className={
                    isCurrent
                      ? 'px-1 py-0.5 rounded bg-emerald-100 text-emerald-900 font-semibold'
                      : 'text-slate-600'
                  }
                >
                  {param}
                </span>
              </React.Fragment>
            );
          })
        )}
        <span className="font-semibold text-emerald-800">)</span>
      </div>

      <p className="text-[11px] text-slate-500 mt-1 leading-relaxed">{fn.description}</p>

      {canPickRange && suggestedRanges.length > 0 && onPickSuggestedRange && (
        <div
          className="mt-2 pt-1.5 border-t border-slate-100"
          onMouseLeave={() => onPreviewRange?.(null)}
        >
          <div className="flex items-center justify-between text-[11px] text-slate-500 mb-1.5">
            <span className="flex items-center gap-1 font-medium text-slate-700">
              <Sparkles className="w-3 h-3 text-emerald-600" />
              <span>一键填入推荐范围</span>
            </span>
            <span className="text-[10px] text-slate-400">Tab 快速填入第 1 项</span>
          </div>
          <div className="flex flex-wrap gap-1.5">
            {suggestedRanges.map((item, idx) => (
              <button
                key={item.id}
                type="button"
                onMouseEnter={() => onPreviewRange?.(item.range)}
                onMouseLeave={() => onPreviewRange?.(null)}
                onClick={() => onPickSuggestedRange(item)}
                className={`px-2 py-1 rounded border text-left transition-colors cursor-pointer flex items-center gap-1.5 ${
                  idx === 0
                    ? 'bg-emerald-50 border-emerald-300 text-emerald-900 hover:bg-emerald-100 font-medium'
                    : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100 hover:border-slate-300'
                }`}
              >
                <span className="text-[11px] truncate max-w-[130px]">{item.label}</span>
                <span className="font-mono-tabular text-[11px] text-emerald-700 font-semibold shrink-0">
                  {item.refText}
                </span>
              </button>
            ))}
          </div>
        </div>
      )}

      {canPickRange && (
        <div className="mt-1.5 pt-1.5 border-t border-slate-100 flex items-center gap-1.5 text-[11px] text-emerald-700 font-medium">
          <MousePointerClick className="w-3.5 h-3.5 shrink-0" />
          <span>也可直接点击列头字母、行号或拖拽单元格选区，Enter 确认</span>
        </div>
      )}
    </div>
  );
};
