import React, { useEffect, useMemo, useState } from 'react';
import { AlertCircle, Eye, History, Loader2, RotateCcw, X } from 'lucide-react';
import type { SheetData, WorkbookData, WorkbookVersion } from '../types/spreadsheet';
import {
  cellKey,
  colIndexToLetter,
  createEvalContext,
  evaluateCell,
  formatDisplayValue,
  resolveEffectiveDecimals,
  resolveEffectiveFormat,
} from '../engine/formula';

interface VersionPreviewModalProps {
  open: boolean;
  authToken: string;
  docId: string;
  versionId: string | null;
  userId: string;
  currentWorkbook: WorkbookData;
  canRestore: boolean;
  onRestoreVersion: (versionId: string) => void;
  onClose: () => void;
}

function getSheetPreviewBounds(sheet: SheetData): { rows: number; cols: number } {
  let maxRow = 0;
  let maxCol = 0;
  for (const [k, cell] of Object.entries(sheet.cells || {})) {
    if (!cell || cell.raw === '') continue;
    const [rStr, cStr] = k.split(',');
    const r = Number(rStr);
    const c = Number(cStr);
    if (Number.isFinite(r) && r > maxRow) maxRow = r;
    if (Number.isFinite(c) && c > maxCol) maxCol = c;
  }
  for (const [cStr, schema] of Object.entries(sheet.colTypes || {})) {
    if (schema?.title?.trim()) {
      const c = Number(cStr);
      if (Number.isFinite(c) && c > maxCol) maxCol = c;
    }
  }
  return {
    rows: Math.min(200, maxRow + 1),
    cols: Math.min(30, maxCol + 1),
  };
}

function formatDateTime(ts: number): string {
  const d = new Date(ts);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

export const VersionPreviewModal: React.FC<VersionPreviewModalProps> = ({
  open,
  authToken,
  docId,
  versionId,
  userId,
  currentWorkbook,
  canRestore,
  onRestoreVersion,
  onClose,
}) => {
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [versionData, setVersionData] = useState<WorkbookVersion | null>(null);
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [confirming, setConfirming] = useState(false);

  useEffect(() => {
    if (!open || !versionId || !authToken) return;
    let cancelled = false;
    setLoading(true);
    setError(null);
    setConfirming(false);
    setActiveSheetIdx(0);

    fetch(
      `/api/workbooks/${encodeURIComponent(docId)}/versions/${encodeURIComponent(versionId)}`,
      {
        headers: { Authorization: `Bearer ${authToken}` },
      }
    )
      .then(async (res) => {
        if (!res.ok) {
          const data = (await res.json().catch(() => ({}))) as { error?: string };
          throw new Error(data.error || `加载失败 (${res.status})`);
        }
        return (await res.json()) as { version: WorkbookVersion };
      })
      .then((data) => {
        if (!cancelled) {
          setVersionData(data.version);
        }
      })
      .catch((err) => {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : '加载版本快照失败');
        }
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [open, authToken, docId, versionId, userId]);

  const snapshotWorkbook = useMemo<WorkbookData | null>(() => {
    if (!versionData?.sheetSnapshots) return null;
    return {
      ...currentWorkbook,
      title: versionData.workbookTitle || currentWorkbook.title,
      sheets: versionData.sheetSnapshots,
    };
  }, [currentWorkbook, versionData]);

  const evalCtx = useMemo(
    () => (snapshotWorkbook ? createEvalContext(snapshotWorkbook) : null),
    [snapshotWorkbook]
  );

  const sheets = versionData?.sheetSnapshots || [];
  const activeSheet = sheets[activeSheetIdx] || sheets[0] || null;
  const currentMatchingSheet = useMemo(
    () => (activeSheet ? currentWorkbook.sheets.find((s) => s.id === activeSheet.id) || null : null),
    [activeSheet, currentWorkbook.sheets]
  );

  const bounds = useMemo(
    () => (activeSheet ? getSheetPreviewBounds(activeSheet) : { rows: 0, cols: 0 }),
    [activeSheet]
  );

  const diffCount = useMemo(() => {
    if (!activeSheet || !currentMatchingSheet) return 0;
    const keys = new Set([
      ...Object.keys(activeSheet.cells || {}),
      ...Object.keys(currentMatchingSheet.cells || {}),
    ]);
    let diffs = 0;
    for (const k of keys) {
      const a = activeSheet.cells?.[k]?.raw ?? '';
      const b = currentMatchingSheet.cells?.[k]?.raw ?? '';
      if (a !== b) diffs++;
    }
    return diffs;
  }, [activeSheet, currentMatchingSheet]);

  if (!open || !versionId) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <div className="fixed inset-0 bg-slate-900/45" onClick={onClose} />
      <div className="relative w-full max-w-4xl max-h-[88vh] bg-white border border-slate-200 rounded-xl shadow-2xl flex flex-col overflow-hidden z-10">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <span className="w-7 h-7 rounded-md bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
              <Eye className="w-4 h-4" />
            </span>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <h2 className="text-sm font-semibold text-slate-900 truncate">
                  {versionData?.label || versionData?.summary || '历史版本预览'}
                </h2>
                {versionData && (
                  <span className="text-[11px] font-mono-tabular px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 shrink-0">
                    r{versionData.revision}
                  </span>
                )}
              </div>
              {versionData && (
                <p className="text-[11px] text-slate-500 mt-0.5 truncate">
                  由 {versionData.actorName} 保存于 {formatDateTime(versionData.createdAt)} · {versionData.summary}
                </p>
              )}
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            data-tip="关闭版本预览"
            className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded cursor-pointer shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Sheet tabs + Diff summary */}
        {sheets.length > 0 && (
          <div className="px-5 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-3 shrink-0">
            <div className="flex items-center gap-1 overflow-x-auto">
              {sheets.map((s, idx) => (
                <button
                  key={s.id}
                  type="button"
                  onClick={() => setActiveSheetIdx(idx)}
                  className={`h-7 px-3 text-xs rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    idx === activeSheetIdx
                      ? 'bg-white text-emerald-800 font-semibold border border-slate-200 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-200/60'
                  }`}
                >
                  {s.name}
                </button>
              ))}
            </div>

            <div className="text-[11px] text-slate-500 shrink-0 flex items-center gap-2">
              {diffCount > 0 ? (
                <span className="text-amber-700 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded">
                  与当前版本共有 {diffCount} 处单元格差异（黄色高亮）
                </span>
              ) : (
                <span className="text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded">
                  此工作表与当前版本内容一致
                </span>
              )}
            </div>
          </div>
        )}

        {/* Body */}
        <div className="flex-1 overflow-auto bg-white">
          {loading ? (
            <div className="h-64 flex items-center justify-center gap-2 text-xs text-slate-500">
              <Loader2 className="w-4 h-4 animate-spin text-emerald-700" />
              <span>正在加载版本快照...</span>
            </div>
          ) : error ? (
            <div className="h-64 flex items-center justify-center gap-2 text-xs text-red-600">
              <AlertCircle className="w-4 h-4" />
              <span>{error}</span>
            </div>
          ) : !activeSheet || bounds.cols === 0 ? (
            <div className="h-64 flex items-center justify-center text-xs text-slate-400">
              该工作表在此历史版本中为空或您暂无查看权限
            </div>
          ) : (
            <table className="w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-slate-100">
                <tr>
                  <th className="w-11 px-2 py-1.5 text-center font-medium text-slate-500 border-b border-r border-slate-200 bg-slate-100">
                    #
                  </th>
                  {Array.from({ length: bounds.cols }).map((_, c) => {
                    const colTitle = activeSheet.colTypes?.[c]?.title?.trim();
                    const letter = colIndexToLetter(c);
                    return (
                      <th
                        key={c}
                        className="px-2.5 py-1.5 text-left font-semibold text-slate-700 border-b border-r border-slate-200 whitespace-nowrap min-w-[100px]"
                      >
                        <span className="text-slate-400 font-normal mr-1">{letter}</span>
                        <span>{colTitle || `列 ${letter}`}</span>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {Array.from({ length: bounds.rows }).map((_, r) => (
                  <tr key={r} className="hover:bg-slate-50/70">
                    <td className="px-2 py-1.5 text-center font-mono-tabular text-slate-400 border-b border-r border-slate-200 bg-slate-50/60">
                      {r + 1}
                    </td>
                    {Array.from({ length: bounds.cols }).map((__, c) => {
                      const k = cellKey(r, c);
                      const cell = activeSheet.cells?.[k];
                      const currentRaw = currentMatchingSheet?.cells?.[k]?.raw ?? '';
                      const snapRaw = cell?.raw ?? '';
                      const isChanged = Boolean(currentMatchingSheet) && snapRaw !== currentRaw;

                      let display = '';
                      if (cell && cell.raw !== '' && evalCtx) {
                        const val = evaluateCell(evalCtx, activeSheet.id, r, c);
                        const colSchema = activeSheet.colTypes?.[c];
                        const fmt = resolveEffectiveFormat(cell.style?.numberFormat, colSchema);
                        const dec = resolveEffectiveDecimals(cell.style, colSchema, fmt);
                        display = formatDisplayValue(val, fmt, dec) || cell.raw;
                      }

                      return (
                        <td
                          key={c}
                          data-tip={
                            isChanged
                              ? `当前版本：${currentRaw || '(空)'} | 此历史版本：${snapRaw || '(空)'}`
                              : cell?.raw?.startsWith('=')
                              ? `公式: ${cell.raw}`
                              : undefined
                          }
                          className={`px-2.5 py-1.5 border-b border-r border-slate-200 whitespace-nowrap max-w-[240px] truncate ${
                            isChanged
                              ? 'bg-amber-50/90 text-amber-950 font-medium'
                              : 'text-slate-700'
                          }`}
                        >
                          {cell?.image ? (
                            <span className="inline-flex items-center gap-1.5 max-w-full align-middle">
                              <img
                                src={cell.image.url}
                                alt={cell.image.name}
                                className="w-5 h-5 rounded object-cover border border-slate-200 shrink-0"
                              />
                              <span className="truncate">{cell.image.name}</span>
                            </span>
                          ) : (
                            display || <span className="text-slate-300">—</span>
                          )}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-3 shrink-0">
          <div className="text-[11px] text-slate-500 flex items-center gap-1.5">
            <History className="w-3.5 h-3.5 text-slate-400" />
            <span>恢复历史版本前，系统会自动为当前状态保留一份备份快照，可随时撤销恢复。</span>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onClose}
              className="h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-100 rounded-md cursor-pointer"
            >
              关闭
            </button>
            {canRestore && versionData && (
              confirming ? (
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => setConfirming(false)}
                    className="h-8 px-2.5 text-xs text-slate-600 hover:bg-slate-200 rounded-md cursor-pointer"
                  >
                    取消
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onRestoreVersion(versionData.id);
                      onClose();
                    }}
                    className="h-8 px-3 text-xs font-medium bg-emerald-700 hover:bg-emerald-800 text-white rounded-md flex items-center gap-1.5 cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>确认恢复至 r{versionData.revision}</span>
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirming(true)}
                  data-tip="将工作簿恢复到此历史快照"
                  className="h-8 px-3 text-xs font-medium bg-emerald-700 hover:bg-emerald-800 text-white rounded-md flex items-center gap-1.5 cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>恢复到此版本</span>
                </button>
              )
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
