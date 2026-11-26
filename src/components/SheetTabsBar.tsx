import React, { useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  ArrowRight,
  Check,
  ChevronLeft,
  ChevronRight,
  Copy,
  EyeOff,
  List,
  Lock,
  Pencil,
  Plus,
  Shield,
  Trash2,
  X,
} from 'lucide-react';
import type { SheetData } from '../types/spreadsheet';
import type { SelectionStats } from '../engine/formula';
import { canEditSheet, resolveSheetRole } from '../engine/permissions';

interface SheetTabsBarProps {
  sheets: SheetData[];
  activeSheetId: string;
  workbookOwnerId?: string;
  selfUserId: string;
  stats: SelectionStats;
  onSelectSheet: (sheetId: string) => void;
  onAddSheet: () => void;
  onDuplicateSheet: (sheetId: string) => void;
  onRenameSheet: (sheetId: string, name: string) => void;
  onDeleteSheet: (sheetId: string) => void;
  onReorderSheets: (sheetIds: string[]) => void;
}

function formatStatNumber(val: number): string {
  const rounded = Math.round(val * 10000) / 10000;
  return rounded.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
}

export const SheetTabsBar: React.FC<SheetTabsBarProps> = ({
  sheets,
  activeSheetId,
  workbookOwnerId,
  selfUserId,
  stats,
  onSelectSheet,
  onAddSheet,
  onDuplicateSheet,
  onRenameSheet,
  onDeleteSheet,
  onReorderSheets,
}) => {
  const tabsScrollRef = useRef<HTMLDivElement>(null);
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [draftName, setDraftName] = useState('');
  const [allSheetsOpen, setAllSheetsOpen] = useState(false);
  const [draggingSheetId, setDraggingSheetId] = useState<string | null>(null);
  const [dragOverSheetId, setDragOverSheetId] = useState<string | null>(null);
  const [confirmDeleteSheet, setConfirmDeleteSheet] = useState<SheetData | null>(null);
  const [tabMenu, setTabMenu] = useState<{
    sheetId: string;
    x: number;
    y: number;
    canEdit: boolean;
  } | null>(null);

  useEffect(() => {
    const close = () => {
      setTabMenu(null);
      setAllSheetsOpen(false);
    };
    window.addEventListener('click', close);
    return () => window.removeEventListener('click', close);
  }, []);

  useEffect(() => {
    if (!confirmDeleteSheet) return;
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setConfirmDeleteSheet(null);
    };
    window.addEventListener('keydown', handleEsc);
    return () => window.removeEventListener('keydown', handleEsc);
  }, [confirmDeleteSheet]);

  useEffect(() => {
    const container = tabsScrollRef.current;
    if (!container) return;
    const activeEl = container.querySelector<HTMLElement>(`[data-sheet-id="${activeSheetId}"]`);
    activeEl?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'smooth' });
  }, [activeSheetId, sheets.length]);

  const scrollTabs = (delta: number) => {
    tabsScrollRef.current?.scrollBy({ left: delta, behavior: 'smooth' });
  };

  const moveSheetByOffset = (sheetId: string, offset: -1 | 1) => {
    const idx = sheets.findIndex((s) => s.id === sheetId);
    if (idx === -1) return;
    const nextIdx = idx + offset;
    if (nextIdx < 0 || nextIdx >= sheets.length) return;
    const nextIds = sheets.map((s) => s.id);
    const [moved] = nextIds.splice(idx, 1);
    nextIds.splice(nextIdx, 0, moved);
    onReorderSheets(nextIds);
  };

  const requestDeleteSheet = (sheetId: string) => {
    if (sheets.length <= 1) return;
    const target = sheets.find((s) => s.id === sheetId);
    if (!target) return;
    setConfirmDeleteSheet(target);
  };

  const confirmDeleteNonEmptyCount = confirmDeleteSheet
    ? Object.values(confirmDeleteSheet.cells || {}).filter((c) => c && c.raw !== '').length
    : 0;

  return (
    <footer className="h-9 bg-[#F4F6F8] border-t border-slate-200 px-2 flex items-center justify-between gap-3 select-none shrink-0 z-20">
      {/* Left: Excel-style Sheet Navigation Controls + Tabs + Trailing Add (+) */}
      <div className="flex items-center min-w-0 flex-1 h-full">
        {/* Excel-style Scroll Arrows & All-Sheets Menu */}
        <div className="flex items-center gap-0.5 pr-1.5 mr-1 border-r border-slate-300/80 shrink-0">
          <button
            type="button"
            onClick={() => scrollTabs(-160)}
            data-tip="向左滚动工作表标签"
            aria-label="向左滚动工作表标签"
            className="h-6 w-5 flex items-center justify-center rounded text-slate-500 hover:text-slate-900 hover:bg-slate-200/70 transition-colors cursor-pointer"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => scrollTabs(160)}
            data-tip="向右滚动工作表标签"
            aria-label="向右滚动工作表标签"
            className="h-6 w-5 flex items-center justify-center rounded text-slate-500 hover:text-slate-900 hover:bg-slate-200/70 transition-colors cursor-pointer"
          >
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
          <div className="relative">
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                setTabMenu(null);
                setAllSheetsOpen((v) => !v);
              }}
              data-tip="查看并快速切换全部工作表"
              aria-label="查看全部工作表列表"
              className={`h-6 w-6 flex items-center justify-center rounded transition-colors cursor-pointer ${
                allSheetsOpen
                  ? 'bg-emerald-100 text-emerald-800'
                  : 'text-slate-500 hover:text-slate-900 hover:bg-slate-200/70'
              }`}
            >
              <List className="w-3.5 h-3.5" />
            </button>

            {allSheetsOpen && (
              <div
                onClick={(e) => e.stopPropagation()}
                className="absolute left-0 bottom-8 w-56 max-h-72 overflow-y-auto bg-white border border-slate-200 rounded-lg shadow-xl py-1 z-50"
              >
                <div className="px-3 py-1.5 text-[11px] font-semibold text-slate-400 border-b border-slate-100">
                  全部工作表 ({sheets.length})
                </div>
                {sheets.map((s) => {
                  const isActive = s.id === activeSheetId;
                  const role = resolveSheetRole({ ownerId: workbookOwnerId }, s, selfUserId);
                  return (
                    <button
                      key={s.id}
                      type="button"
                      onClick={() => {
                        onSelectSheet(s.id);
                        setAllSheetsOpen(false);
                      }}
                      className={`w-full px-3 py-1.5 text-left text-xs flex items-center justify-between gap-2 cursor-pointer transition-colors ${
                        isActive
                          ? 'bg-emerald-50 text-emerald-800 font-semibold'
                          : 'text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      <span className="flex items-center gap-1.5 min-w-0">
                        {role === 'none' ? (
                          <EyeOff className="w-3 h-3 text-red-500 shrink-0" />
                        ) : role === 'viewer' ? (
                          <Lock className="w-3 h-3 text-amber-600 shrink-0" />
                        ) : null}
                        <span className="truncate">{s.name}</span>
                      </span>
                      {isActive && <Check className="w-3.5 h-3.5 text-emerald-700 shrink-0" />}
                    </button>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Scrollable Sheet Tabs */}
        <div
          ref={tabsScrollRef}
          className="flex items-end h-full overflow-x-auto min-w-0 sheet-scroll"
        >
          {sheets.map((sheet) => {
            const isActive = sheet.id === activeSheetId;
            const role = resolveSheetRole({ ownerId: workbookOwnerId }, sheet, selfUserId);
            const canEdit = canEditSheet(role);
            const hasPermRule = Boolean(sheet.permission && sheet.permission.mode !== 'all_edit');
            const isDragTarget = dragOverSheetId === sheet.id && draggingSheetId !== sheet.id;

            if (renamingId === sheet.id) {
              return (
                <div
                  key={sheet.id}
                  className="h-8 px-1.5 bg-white border-x border-b-2 border-x-slate-300 border-b-emerald-700 flex items-center shrink-0"
                >
                  <input
                    type="text"
                    autoFocus
                    value={draftName}
                    onChange={(e) => setDraftName(e.target.value)}
                    onBlur={() => {
                      if (draftName.trim()) onRenameSheet(sheet.id, draftName.trim());
                      setRenamingId(null);
                    }}
                    onKeyDown={(e) => {
                      e.stopPropagation();
                      if (e.key === 'Enter') {
                        if (draftName.trim()) onRenameSheet(sheet.id, draftName.trim());
                        setRenamingId(null);
                      } else if (e.key === 'Escape') {
                        setRenamingId(null);
                      }
                    }}
                    className="h-6 px-1.5 text-xs font-medium bg-white border border-emerald-600 rounded outline-none w-28 select-text"
                  />
                </div>
              );
            }

            return (
              <div
                key={sheet.id}
                data-sheet-id={sheet.id}
                draggable={sheets.length > 1}
                onDragStart={(e) => {
                  setDraggingSheetId(sheet.id);
                  e.dataTransfer.effectAllowed = 'move';
                }}
                onDragOver={(e) => {
                  if (!draggingSheetId || draggingSheetId === sheet.id) return;
                  e.preventDefault();
                  setDragOverSheetId(sheet.id);
                }}
                onDragLeave={() => {
                  if (dragOverSheetId === sheet.id) setDragOverSheetId(null);
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  if (draggingSheetId && draggingSheetId !== sheet.id) {
                    const ids = sheets.map((s) => s.id);
                    const fromIdx = ids.indexOf(draggingSheetId);
                    const toIdx = ids.indexOf(sheet.id);
                    if (fromIdx !== -1 && toIdx !== -1) {
                      const [moved] = ids.splice(fromIdx, 1);
                      ids.splice(toIdx, 0, moved);
                      onReorderSheets(ids);
                    }
                  }
                  setDraggingSheetId(null);
                  setDragOverSheetId(null);
                }}
                onDragEnd={() => {
                  setDraggingSheetId(null);
                  setDragOverSheetId(null);
                }}
                onClick={() => onSelectSheet(sheet.id)}
                onDoubleClick={() => {
                  if (!canEdit) return;
                  setRenamingId(sheet.id);
                  setDraftName(sheet.name);
                }}
                onContextMenu={(e) => {
                  e.preventDefault();
                  onSelectSheet(sheet.id);
                  const menuW = 168;
                  const menuH = 210;
                  const clampedX = Math.max(8, Math.min(e.clientX, window.innerWidth - menuW - 8));
                  const clampedY = Math.max(48, e.clientY - menuH);
                  setAllSheetsOpen(false);
                  setTabMenu({
                    sheetId: sheet.id,
                    x: clampedX,
                    y: clampedY,
                    canEdit,
                  });
                }}
                data-tip={
                  role === 'none'
                    ? `${sheet.name}（无权查看）`
                    : role === 'viewer'
                    ? `${sheet.name}（只读权限）`
                    : '点击切换工作表 · 双击重命名 · 拖拽调序 · 右键管理'
                }
                className={`relative h-8 px-3.5 flex items-center gap-1.5 text-xs transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  isActive
                    ? 'bg-white text-[#007A55] font-semibold border-x border-x-slate-300/90 border-b-2 border-b-[#007A55] z-10'
                    : 'text-slate-600 hover:text-slate-900 hover:bg-slate-200/60 border-r border-slate-200'
                } ${isDragTarget ? 'bg-emerald-50 ring-1 ring-inset ring-emerald-600' : ''}`}
              >
                {role === 'none' ? (
                  <EyeOff className="w-3 h-3 text-red-500 shrink-0" />
                ) : role === 'viewer' ? (
                  <Lock className="w-3 h-3 text-amber-600 shrink-0" />
                ) : hasPermRule ? (
                  <Shield className="w-3 h-3 text-emerald-700 shrink-0" />
                ) : null}
                <span>{sheet.name}</span>
              </div>
            );
          })}

          {/* Excel-style Trailing Add Sheet (+) Button */}
          <button
            type="button"
            onClick={onAddSheet}
            data-tip="新建工作表"
            aria-label="新建工作表"
            className="ml-1.5 mb-1 h-6 w-6 flex items-center justify-center rounded-full text-slate-600 hover:text-emerald-800 hover:bg-slate-200/80 transition-colors shrink-0 cursor-pointer"
          >
            <Plus className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Right: Selection Statistics (Clean unboxed tabular text) */}
      <div className="flex items-center gap-3 text-xs text-slate-500 whitespace-nowrap shrink-0 tabular-nums pr-1">
        {stats.count > 0 && (
          <>
            <span>计数 {stats.count}</span>
            {stats.numericCount > 0 && (
              <>
                <span aria-hidden="true">·</span>
                <span>求和 {formatStatNumber(stats.sum)}</span>
                {stats.average !== null && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span>均值 {formatStatNumber(stats.average)}</span>
                  </>
                )}
                {stats.min !== null && stats.max !== null && stats.numericCount > 1 && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span>
                      范围 {formatStatNumber(stats.min)} ~ {formatStatNumber(stats.max)}
                    </span>
                  </>
                )}
              </>
            )}
          </>
        )}
      </div>

      {/* Excel-style Sheet Tab Context Menu */}
      {tabMenu && (() => {
        const idx = sheets.findIndex((s) => s.id === tabMenu.sheetId);
        const targetSheet = idx >= 0 ? sheets[idx] : undefined;
        const targetRole = targetSheet
          ? resolveSheetRole({ ownerId: workbookOwnerId }, targetSheet, selfUserId)
          : 'none';
        const canMoveLeft = idx > 0;
        const canMoveRight = idx >= 0 && idx < sheets.length - 1;
        return (
          <div
            style={{ left: tabMenu.x, top: tabMenu.y }}
            onClick={(e) => e.stopPropagation()}
            className="fixed w-44 bg-white border border-slate-200 rounded-lg shadow-xl py-1 z-50 text-xs text-slate-700"
          >
            <button
              type="button"
              onClick={() => {
                onAddSheet();
                setTabMenu(null);
              }}
              className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 whitespace-nowrap cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5 text-slate-500 shrink-0" />
              <span>插入工作表</span>
            </button>
            {tabMenu.canEdit && (
              <button
                type="button"
                onClick={() => {
                  if (targetSheet) {
                    setRenamingId(targetSheet.id);
                    setDraftName(targetSheet.name);
                  }
                  setTabMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 whitespace-nowrap cursor-pointer"
              >
                <Pencil className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                <span>重命名</span>
              </button>
            )}
            {targetRole !== 'none' && (
              <button
                type="button"
                onClick={() => {
                  onDuplicateSheet(tabMenu.sheetId);
                  setTabMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 whitespace-nowrap cursor-pointer"
              >
                <Copy className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                <span>复制工作表</span>
              </button>
            )}

            {sheets.length > 1 && (
              <>
                <div className="my-1 border-t border-slate-100" />
                <button
                  type="button"
                  disabled={!canMoveLeft}
                  onClick={() => {
                    moveSheetByOffset(tabMenu.sheetId, -1);
                    setTabMenu(null);
                  }}
                  className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer disabled:opacity-35 disabled:cursor-not-allowed"
                >
                  <ArrowLeft className="w-3.5 h-3.5 text-slate-500" />
                  <span>向左移动</span>
                </button>
                <button
                  type="button"
                  disabled={!canMoveRight}
                  onClick={() => {
                    moveSheetByOffset(tabMenu.sheetId, 1);
                    setTabMenu(null);
                  }}
                  className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer disabled:opacity-35 disabled:cursor-not-allowed"
                >
                  <ArrowRight className="w-3.5 h-3.5 text-slate-500" />
                  <span>向右移动</span>
                </button>
              </>
            )}

            {tabMenu.canEdit && sheets.length > 1 && (
              <>
                <div className="my-1 border-t border-slate-100" />
                <button
                  type="button"
                  onClick={() => {
                    requestDeleteSheet(tabMenu.sheetId);
                    setTabMenu(null);
                  }}
                  className="w-full px-3 py-1.5 hover:bg-red-50 text-red-600 flex items-center gap-2 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>删除工作表</span>
                </button>
              </>
            )}
          </div>
        );
      })()}

      {/* Delete Sheet Confirmation Warning Modal */}
      {confirmDeleteSheet && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4"
          onClick={() => setConfirmDeleteSheet(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-sm bg-white border border-slate-200 rounded-xl shadow-2xl overflow-hidden"
          >
            <div className="px-4 py-3 border-b border-slate-100 flex items-center justify-between">
              <div className="flex items-center gap-2 text-sm font-semibold text-slate-900">
                <span className="w-6 h-6 rounded-full bg-red-50 text-red-600 flex items-center justify-center shrink-0">
                  <AlertTriangle className="w-3.5 h-3.5" />
                </span>
                <span>删除工作表提醒</span>
              </div>
              <button
                type="button"
                onClick={() => setConfirmDeleteSheet(null)}
                data-tip="关闭"
                aria-label="关闭"
                className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="px-4 py-4 space-y-2">
              <p className="text-xs font-medium text-slate-800 leading-relaxed">
                确定要永久删除工作表「{confirmDeleteSheet.name}」吗？
              </p>
              <p className="text-xs text-slate-500 leading-relaxed">
                {confirmDeleteNonEmptyCount > 0
                  ? `该工作表当前包含 ${confirmDeleteNonEmptyCount} 个有值单元格，删除后将从当前工作簿中移除（如有需要可通过右上角「版本历史」找回）。`
                  : '删除后该空白工作表将从当前工作簿中移除（如有需要可通过右上角「版本历史」找回）。'}
              </p>
            </div>

            <div className="px-4 py-3 bg-slate-50 border-t border-slate-100 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setConfirmDeleteSheet(null)}
                className="h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-100 rounded-md cursor-pointer"
              >
                取消
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteSheet(confirmDeleteSheet.id);
                  setConfirmDeleteSheet(null);
                }}
                className="h-8 px-3 text-xs font-medium text-white bg-red-600 hover:bg-red-700 rounded-md cursor-pointer"
              >
                确认删除
              </button>
            </div>
          </div>
        </div>
      )}
    </footer>
  );
};

