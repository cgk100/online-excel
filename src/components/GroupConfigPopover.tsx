import React, { useEffect, useMemo, useRef } from 'react';
import {
  ChevronsDownUp,
  ChevronsUpDown,
  Layers,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import type { GroupRule, SheetData } from '../types/spreadsheet';
import { colIndexToLetter } from '../engine/formula';
import { ColumnTypeIcon } from './ColumnTypeMenu';

interface GroupConfigPopoverProps {
  open: boolean;
  sheet: SheetData;
  groupBy: GroupRule[];
  onChangeGroupBy: (rules: GroupRule[]) => void;
  onExpandAll: () => void;
  onCollapseAll: () => void;
  onClose: () => void;
}

export const GroupConfigPopover: React.FC<GroupConfigPopoverProps> = ({
  open,
  sheet,
  groupBy,
  onChangeGroupBy,
  onExpandAll,
  onCollapseAll,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    function handleOutside(e: MouseEvent) {
      if (panelRef.current && !panelRef.current.contains(e.target as Node)) {
        onClose();
      }
    }
    function handleEsc(e: KeyboardEvent) {
      if (e.key === 'Escape') onClose();
    }
    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [open, onClose]);

  const columnOptions = useMemo(() => {
    let maxCol = 6;
    for (const k of Object.keys(sheet.cells)) {
      const [, cStr] = k.split(',');
      const c = Number(cStr);
      if (sheet.cells[k]?.raw !== '' && c > maxCol) {
        maxCol = c;
      }
    }
    const cols: { col: number; label: string; rawTitle: string }[] = [];
    for (let c = 0; c <= Math.min(sheet.colCount - 1, maxCol + 1); c++) {
      const title = sheet.colTypes?.[c]?.title?.trim() || '';
      const letter = colIndexToLetter(c);
      cols.push({
        col: c,
        rawTitle: title,
        label: title ? `${title} (${letter})` : `第 ${letter} 列`,
      });
    }
    return cols;
  }, [sheet.cells, sheet.colCount, sheet.colTypes]);

  // Suggest smart columns (select, multi_select, person) not yet used in groupBy
  const suggestedColumns = useMemo(() => {
    const used = new Set(groupBy.map((g) => g.col));
    return columnOptions.filter((opt) => {
      if (used.has(opt.col)) return false;
      const t = sheet.colTypes?.[opt.col]?.type;
      return t === 'select' || t === 'person' || t === 'multi_select' || opt.rawTitle !== '';
    });
  }, [columnOptions, groupBy, sheet.colTypes]);

  if (!open) return null;

  const usedCols = new Set(groupBy.map((g) => g.col));

  const handleAddRule = (preferredCol?: number) => {
    if (groupBy.length >= 3) return;
    const candidate =
      preferredCol !== undefined
        ? preferredCol
        : suggestedColumns[0]?.col ??
          columnOptions.find((o) => !usedCols.has(o.col))?.col ??
          0;
    onChangeGroupBy([...groupBy, { col: candidate, order: 'asc' }]);
  };

  return (
    <div
      ref={panelRef}
      className="fixed top-[88px] right-48 w-[360px] max-w-[calc(100vw-24px)] bg-white border border-slate-200 rounded-xl shadow-2xl z-50 select-none overflow-hidden"
    >
      {/* Header */}
      <div className="px-3.5 py-2.5 border-b border-slate-100 flex items-center justify-between">
        <div className="flex items-center gap-2 text-xs font-semibold text-slate-900">
          <Layers className="w-3.5 h-3.5 text-emerald-700" />
          <span>设置分组条件</span>
          <span className="text-[11px] font-normal text-slate-400">最多 3 级</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          data-tip="关闭分组设置 (Esc)"
          className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Body */}
      <div className="p-3 space-y-2.5">
        {groupBy.length === 0 ? (
          <div className="py-2">
            <p className="text-xs text-slate-500 mb-2.5">
              按指定字段将表格记录归类折叠，汇总统计各组数据。
            </p>
            {suggestedColumns.length > 0 && (
              <div className="space-y-1 mb-2.5">
                <div className="text-[11px] font-medium text-slate-400">快速按字段分组</div>
                <div className="flex flex-wrap gap-1.5">
                  {suggestedColumns.slice(0, 4).map((item) => (
                    <button
                      key={item.col}
                      type="button"
                      onClick={() => handleAddRule(item.col)}
                      className="h-7 px-2.5 text-xs text-slate-700 bg-slate-100 hover:bg-emerald-50 hover:text-emerald-800 rounded-md flex items-center gap-1.5 transition-colors cursor-pointer"
                    >
                      <ColumnTypeIcon
                        type={sheet.colTypes?.[item.col]?.type}
                        className="w-3 h-3 text-slate-500"
                      />
                      <span>{item.rawTitle || colIndexToLetter(item.col)}</span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        ) : (
          <div className="space-y-2">
            {groupBy.map((rule, idx) => (
              <div key={idx} className="flex items-center gap-2">
                <span className="w-11 text-[11px] text-slate-500 shrink-0 text-right">
                  {idx === 0 ? '按' : '然后按'}
                </span>

                <select
                  value={rule.col}
                  onChange={(e) => {
                    const nextCol = Number(e.target.value);
                    const next = groupBy.map((r, i) =>
                      i === idx ? { ...r, col: nextCol } : r
                    );
                    onChangeGroupBy(next);
                  }}
                  className="flex-1 h-7 px-2 text-xs bg-white border border-slate-200 rounded focus:border-emerald-600 outline-none min-w-0 cursor-pointer"
                >
                  {columnOptions.map((opt) => (
                    <option
                      key={opt.col}
                      value={opt.col}
                      disabled={opt.col !== rule.col && usedCols.has(opt.col)}
                    >
                      {opt.label}
                    </option>
                  ))}
                </select>

                {/* Asc / Desc Segmented Toggle */}
                <div className="flex items-center bg-slate-100 p-0.5 rounded shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      const next = groupBy.map((r, i) =>
                        i === idx ? { ...r, order: 'asc' as const } : r
                      );
                      onChangeGroupBy(next);
                    }}
                    className={`h-6 px-2 text-[11px] rounded transition-colors cursor-pointer ${
                      rule.order === 'asc'
                        ? 'bg-white text-slate-900 font-medium shadow-xs'
                        : 'text-slate-500 hover:text-slate-800'
                    }`}
                  >
                    升序
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const next = groupBy.map((r, i) =>
                        i === idx ? { ...r, order: 'desc' as const } : r
                      );
                      onChangeGroupBy(next);
                    }}
                    className={`h-6 px-2 text-[11px] rounded transition-colors cursor-pointer ${
                      rule.order === 'desc'
                        ? 'bg-white text-slate-900 font-medium shadow-xs'
                        : 'text-slate-500 hover:text-slate-800'
                    }`}
                  >
                    降序
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => {
                    onChangeGroupBy(groupBy.filter((_, i) => i !== idx));
                  }}
                  data-tip="移除此分组条件"
                  className="p-1 text-slate-400 hover:text-red-600 rounded cursor-pointer shrink-0"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            ))}
          </div>
        )}

        {/* Add Condition + Footer Actions */}
        <div className="pt-2 border-t border-slate-100 flex items-center justify-between gap-2">
          {groupBy.length < 3 ? (
            <button
              type="button"
              onClick={() => handleAddRule()}
              data-tip="添加一层分组条件"
              className="h-7 px-2.5 text-xs font-medium text-emerald-700 hover:bg-emerald-50 rounded flex items-center gap-1 transition-colors cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>添加分组条件</span>
            </button>
          ) : (
            <span className="text-[11px] text-slate-400">已达 3 级分组上限</span>
          )}

          {groupBy.length > 0 && (
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={onExpandAll}
                data-tip="展开所有分组"
                className="h-7 px-2 text-[11px] text-slate-600 hover:bg-slate-100 rounded flex items-center gap-1 cursor-pointer"
              >
                <ChevronsUpDown className="w-3 h-3" />
                <span>展开</span>
              </button>
              <button
                type="button"
                onClick={onCollapseAll}
                data-tip="折叠所有分组"
                className="h-7 px-2 text-[11px] text-slate-600 hover:bg-slate-100 rounded flex items-center gap-1 cursor-pointer"
              >
                <ChevronsDownUp className="w-3 h-3" />
                <span>折叠</span>
              </button>
              <button
                type="button"
                onClick={() => onChangeGroupBy([])}
                data-tip="清除全部分组规则"
                className="h-7 px-2 text-[11px] text-red-600 hover:bg-red-50 rounded cursor-pointer"
              >
                清除
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
