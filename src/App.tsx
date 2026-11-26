import { useCallback, useEffect, useMemo, useState } from 'react';
import { EyeOff, Lock, Shield } from 'lucide-react';
import type {
  AuthSession,
  CellComment,
  CellCoord,
  CellData,
  CellPatch,
  CellStyle,
  Collaborator,
  ColumnSchema,
  GroupRule,
  SelectionRange,
  SheetData,
  SheetPermission,
} from './types/spreadsheet';
import { useCollaborativeWorkbook } from './hooks/useCollaborativeWorkbook';
import { createEmptySheet } from './engine/seed';
import {
  cellKey,
  clampDecimals,
  colIndexToLetter,
  computeSelectionStats,
  createEvalContext,
  evaluateCell,
  formatRangeLabel,
  inferNumberDecimals,
  normalizeInputForColumnType,
  normalizeRange,
  parseCellAddress,
  resolveEffectiveDecimals,
  resolveEffectiveFormat,
  shiftFormulaReferences,
} from './engine/formula';
import { balanceFormulaParens } from './engine/formulaCatalog';
import { getColumnTypeLabel } from './components/ColumnTypeMenu';
import { exportSheetToCsv, exportWorkbookToXlsx, importFileToSheet } from './utils/xlsxIo';
import { uploadSpreadsheetImage } from './utils/imageUpload';
import { TopHeader } from './components/TopHeader';
import { FormatToolbar } from './components/FormatToolbar';
import { FormulaBar, type AutoFormulaFn } from './components/FormulaBar';
import { SpreadsheetGrid } from './components/SpreadsheetGrid';
import { SheetTabsBar } from './components/SheetTabsBar';
import { FindReplaceModal } from './components/FindReplaceModal';
import { WorkbookDrawer } from './components/WorkbookDrawer';
import { GroupConfigPopover } from './components/GroupConfigPopover';
import { CollabActivityDrawer, type CollabDrawerTab } from './components/CollabActivityDrawer';
import { CellCommentPopover } from './components/CellCommentPopover';
import { SheetPermissionModal } from './components/SheetPermissionModal';
import { VersionPreviewModal } from './components/VersionPreviewModal';
import { GlobalTooltipLayer } from './components/GlobalTooltipLayer';
import { RowHeightModal } from './components/RowHeightModal';
import { LoginPage } from './components/LoginPage';
import { buildDisplayRows, findNextEmptyRowIndex } from './engine/grouping';
import {
  canEditSheet,
  canExportSheet,
  canViewSheet,
  getSheetPermissionLabel,
  resolveSheetRole,
} from './engine/permissions';

function getInitialDocId(): string {
  const params = new URLSearchParams(window.location.search);
  return params.get('doc')?.trim() || 'q4-budget';
}

export default function App() {
  const [docId, setDocId] = useState<string>(() => getInitialDocId());
  const [authSession, setAuthSession] = useState<AuthSession | null>(null);
  const [authNotice, setAuthNotice] = useState<string | null>(null);

  const handleAuthExpired = useCallback(() => {
    setAuthSession(null);
    setAuthNotice('登录会话已过期或失效，请重新登录');
  }, []);

  const handleLogout = useCallback(async () => {
    const token = authSession?.token;
    setAuthSession(null);
    setAuthNotice(null);
    setDrawerOpen(false);
    setActivityDrawerOpen(false);
    setPreviewVersionId(null);
    setCommentTarget(null);
    if (token) {
      try {
        await fetch('/api/auth/logout', {
          method: 'POST',
          headers: { Authorization: `Bearer ${token}` },
        });
      } catch {
        // Ignore network errors on logout
      }
    }
  }, [authSession?.token]);

  const {
    workbook,
    collaborators,
    selfClientId,
    selfUserId,
    connectionState,
    userName,
    canUndo,
    canRedo,
    recentlyUpdatedCells,
    lastPermissionError,
    lastRestoreEvent,
    applyCellPatches,
    undo,
    redo,
    sendCursorMove,
    sendEditingState,
    addSheet,
    renameSheet,
    deleteSheet,
    reorderSheets,
    resizeSheet,
    setColumnType,
    setGroupBy,
    replaceSheet,
    renameWorkbook,
    renameSelf,
    updateSheetPermission,
    addComment,
    resolveComment,
    deleteComment,
    createVersion,
    restoreVersion,
  } = useCollaborativeWorkbook(docId, authSession, handleAuthExpired);

  const [activeSheetId, setActiveSheetId] = useState<string>('');
  const [selection, setSelection] = useState<SelectionRange>({
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  });
  const [editingCell, setEditingCell] = useState<CellCoord | null>(null);
  const [editDraft, setEditDraft] = useState<string>('');
  const [findOpen, setFindOpen] = useState(false);
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [groupPopoverOpen, setGroupPopoverOpen] = useState(false);
  const [permissionModalSheetId, setPermissionModalSheetId] = useState<string | null>(null);
  const [collapsedGroups, setCollapsedGroups] = useState<Set<string>>(() => new Set());
  const [followingClientId, setFollowingClientId] = useState<string | null>(null);
  const [activityDrawerOpen, setActivityDrawerOpen] = useState(false);
  const [activityDrawerTab, setActivityDrawerTab] = useState<CollabDrawerTab>('activity');
  const [previewVersionId, setPreviewVersionId] = useState<string | null>(null);
  const [lastSeenActivityId, setLastSeenActivityId] = useState<string | null>(null);
  const [commentTarget, setCommentTarget] = useState<{
    sheetId: string;
    row: number;
    col: number;
  } | null>(null);
  const [scrollTarget, setScrollTarget] = useState<CellCoord | null>(null);
  const [rowHeightModalRows, setRowHeightModalRows] = useState<number[] | null>(null);
  const [sortStateBySheet, setSortStateBySheet] = useState<
    Record<string, { col: number; direction: 'asc' | 'desc' }>
  >({});
  const [toast, setToast] = useState<string | null>(null);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    setTimeout(() => {
      setToast((prev) => (prev === msg ? null : prev));
    }, 2600);
  }, []);

  useEffect(() => {
    if (lastPermissionError?.message) {
      showToast(lastPermissionError.message);
    }
  }, [lastPermissionError, showToast]);

  useEffect(() => {
    if (!lastRestoreEvent) return;
    const actorPrefix =
      lastRestoreEvent.actorName === userName ? '' : `由 ${lastRestoreEvent.actorName} `;
    showToast(`已${actorPrefix}恢复至版本 r${lastRestoreEvent.revision}`);
    setPreviewVersionId(null);
  }, [lastRestoreEvent, showToast, userName]);

  // Ensure activeSheetId points to an existing (preferably accessible) sheet in workbook
  useEffect(() => {
    if (!workbook || workbook.sheets.length === 0) return;
    const exists = workbook.sheets.some((s) => s.id === activeSheetId);
    if (!exists) {
      const firstVisible =
        workbook.sheets.find((s) => canViewSheet(resolveSheetRole(workbook, s, selfUserId))) ||
        workbook.sheets[0];
      setActiveSheetId(firstVisible.id);
      setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
      setEditingCell(null);
    }
  }, [workbook, activeSheetId, selfUserId]);

  const activeSheet: SheetData | null = useMemo(() => {
    if (!workbook) return null;
    return workbook.sheets.find((s) => s.id === activeSheetId) || workbook.sheets[0] || null;
  }, [workbook, activeSheetId]);

  const activeSheetRole = useMemo(
    () => resolveSheetRole(workbook, activeSheet, selfUserId),
    [workbook, activeSheet, selfUserId]
  );
  const canEditActive = canEditSheet(activeSheetRole);
  const canViewActive = canViewSheet(activeSheetRole);
  const canExportActive = canExportSheet(activeSheet, activeSheetRole);

  useEffect(() => {
    if (!canEditActive) {
      setEditingCell(null);
      setGroupPopoverOpen(false);
    }
  }, [canEditActive]);

  const handleSelectDoc = useCallback((nextDocId: string) => {
    setDocId(nextDocId);
    setActiveSheetId('');
    setEditingCell(null);
    setGroupPopoverOpen(false);
    setCollapsedGroups(new Set());
    setFollowingClientId(null);
    setCommentTarget(null);
    setLastSeenActivityId(null);
    const url = new URL(window.location.href);
    url.searchParams.set('doc', nextDocId);
    window.history.replaceState({}, '', url.toString());
  }, []);

  const handleChangeSelection = useCallback(
    (nextSel: SelectionRange) => {
      setSelection(nextSel);
      if (activeSheet) {
        sendCursorMove(activeSheet.id, nextSel);
      }
    },
    [activeSheet, sendCursorMove]
  );

  const handleSelectSheet = useCallback(
    (sheetId: string) => {
      setActiveSheetId(sheetId);
      setEditingCell(null);
      setGroupPopoverOpen(false);
      setCollapsedGroups(new Set());
      setCommentTarget(null);
      const resetSel = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
      setSelection(resetSel);
      sendCursorMove(sheetId, resetSel);
    },
    [sendCursorMove]
  );

  // Active cell raw content & style
  const activeKey = cellKey(selection.start.row, selection.start.col);
  const activeCell = activeSheet?.cells[activeKey];
  const activeStyle: CellStyle = activeCell?.style || {};
  const activeColSchema = activeSheet?.colTypes?.[selection.start.col];
  const effectiveNumberFormat = resolveEffectiveFormat(
    activeStyle.numberFormat,
    activeColSchema
  );
  const effectiveDecimals = resolveEffectiveDecimals(
    activeStyle,
    activeColSchema,
    effectiveNumberFormat
  );

  const formulaBarValue = editingCell
    ? editDraft
    : activeCell?.raw ?? '';

  const getCellLocker = useCallback(
    (sheetId: string, row: number, col: number): Collaborator | undefined =>
      collaborators.find(
        (c) =>
          c.clientId !== selfClientId &&
          c.sheetId === sheetId &&
          c.editingCell &&
          c.editingCell.row === row &&
          c.editingCell.col === col
      ),
    [collaborators, selfClientId]
  );

  const handleBlockedEdit = useCallback(
    (locker: Collaborator, coord: CellCoord) => {
      showToast(
        `「${locker.name}」正在编辑 ${colIndexToLetter(coord.col)}${coord.row + 1}，已锁定以防覆盖`
      );
    },
    [showToast]
  );

  const handleStartEdit = useCallback(
    (coord: CellCoord, initialValue?: string) => {
      if (!activeSheet) return;
      if (!canEditActive) {
        showToast('当前工作表为只读权限，不可编辑');
        return;
      }
      const locker = getCellLocker(activeSheet.id, coord.row, coord.col);
      if (locker) {
        handleBlockedEdit(locker, coord);
        return;
      }
      const existingRaw = activeSheet.cells[cellKey(coord.row, coord.col)]?.raw ?? '';
      const colSchema = activeSheet.colTypes?.[coord.col];
      const defaultFormulaStart =
        initialValue === undefined && existingRaw === '' && colSchema?.type === 'formula'
          ? '='
          : existingRaw;
      const draft = initialValue !== undefined ? initialValue : defaultFormulaStart;
      setEditingCell(coord);
      setEditDraft(draft);
      sendEditingState(activeSheet.id, coord, draft);
    },
    [activeSheet, canEditActive, getCellLocker, handleBlockedEdit, sendEditingState, showToast]
  );

  const handleChangeEditDraft = useCallback(
    (val: string) => {
      setEditDraft(val);
      if (activeSheet && editingCell) {
        sendEditingState(activeSheet.id, editingCell, val);
      }
    },
    [activeSheet, editingCell, sendEditingState]
  );

  const handleCommitEdit = useCallback(
    (moveDir: 'down' | 'right' | 'none' = 'down') => {
      if (!activeSheet || !editingCell) return;
      const k = cellKey(editingCell.row, editingCell.col);
      const existing = activeSheet.cells[k];
      const colSchema = activeSheet.colTypes?.[editingCell.col];
      const balancedDraft = editDraft.startsWith('=') ? balanceFormulaParens(editDraft) : editDraft;
      const normalizedDraft = normalizeInputForColumnType(balancedDraft, colSchema);

      if (normalizedDraft === '' && !existing?.style) {
        if (existing) {
          applyCellPatches(activeSheet.id, [{ key: k, cell: null }]);
        }
      } else if (normalizedDraft !== (existing?.raw ?? '')) {
        applyCellPatches(activeSheet.id, [
          {
            key: k,
            cell: { ...existing, raw: normalizedDraft },
          },
        ]);
      }

      sendEditingState(activeSheet.id, null);
      setEditingCell(null);

      if (moveDir === 'down') {
        const nextRow = Math.min(activeSheet.rowCount - 1, editingCell.row + 1);
        handleChangeSelection({
          start: { row: nextRow, col: editingCell.col },
          end: { row: nextRow, col: editingCell.col },
        });
      } else if (moveDir === 'right') {
        const nextCol = Math.min(activeSheet.colCount - 1, editingCell.col + 1);
        handleChangeSelection({
          start: { row: editingCell.row, col: nextCol },
          end: { row: editingCell.row, col: nextCol },
        });
      }
    },
    [
      activeSheet,
      applyCellPatches,
      editDraft,
      editingCell,
      handleChangeSelection,
      sendEditingState,
    ]
  );

  const handleCancelEdit = useCallback(() => {
    if (activeSheet) {
      sendEditingState(activeSheet.id, null);
    }
    setEditingCell(null);
  }, [activeSheet, sendEditingState]);

  const handleFormulaBarChange = useCallback(
    (val: string) => {
      if (!canEditActive) return;
      if (!editingCell) {
        setEditingCell(selection.start);
      }
      setEditDraft(val);
      if (activeSheet) {
        sendEditingState(activeSheet.id, editingCell || selection.start, val);
      }
    },
    [activeSheet, canEditActive, editingCell, selection.start, sendEditingState]
  );

  const handleFormulaBarCommit = useCallback(
    (val: string) => {
      if (!activeSheet || !canEditActive) return;
      const target = editingCell || selection.start;
      const k = cellKey(target.row, target.col);
      const existing = activeSheet.cells[k];
      const colSchema = activeSheet.colTypes?.[target.col];
      const balancedVal = val.startsWith('=') ? balanceFormulaParens(val) : val;
      const normalized = normalizeInputForColumnType(balancedVal, colSchema);
      if (normalized === '' && !existing?.style) {
        if (existing) applyCellPatches(activeSheet.id, [{ key: k, cell: null }]);
      } else {
        applyCellPatches(activeSheet.id, [{ key: k, cell: { ...existing, raw: normalized } }]);
      }
      sendEditingState(activeSheet.id, null);
      setEditingCell(null);
    },
    [activeSheet, applyCellPatches, canEditActive, editingCell, selection.start, sendEditingState]
  );

  const handleAutoFormula = useCallback(
    (fnName: AutoFormulaFn = 'SUM') => {
      if (!workbook || !activeSheet || !canEditActive) {
        if (!canEditActive) showToast('当前工作表为只读权限，不可编辑');
        return;
      }

      const norm = normalizeRange(selection);
      const ctx = createEvalContext(workbook);
      const isNumericCell = (r: number, c: number): boolean => {
        const cell = activeSheet.cells[cellKey(r, c)];
        if (!cell || cell.raw.trim() === '') return false;
        const res = evaluateCell(ctx, activeSheet.id, r, c);
        return typeof res === 'number' && Number.isFinite(res);
      };

      const formatRef = (r1: number, c1: number, r2: number, c2: number) => {
        const a = `${colIndexToLetter(c1)}${r1 + 1}`;
        const b = `${colIndexToLetter(c2)}${r2 + 1}`;
        return a === b ? a : `${a}:${b}`;
      };

      const isSingleCell = norm.minRow === norm.maxRow && norm.minCol === norm.maxCol;
      if (isSingleCell) {
        const target = { row: norm.minRow, col: norm.minCol };
        let startRow = target.row - 1;
        while (startRow >= 0 && isNumericCell(startRow, target.col)) {
          startRow -= 1;
        }
        startRow += 1;

        if (startRow <= target.row - 1) {
          const formula = `=${fnName}(${formatRef(startRow, target.col, target.row - 1, target.col)})`;
          handleStartEdit(target, formula);
          return;
        }

        let startCol = target.col - 1;
        while (startCol >= 0 && isNumericCell(target.row, startCol)) {
          startCol -= 1;
        }
        startCol += 1;

        if (startCol <= target.col - 1) {
          const formula = `=${fnName}(${formatRef(target.row, startCol, target.row, target.col - 1)})`;
          handleStartEdit(target, formula);
          return;
        }

        handleStartEdit(target, `=${fnName}(`);
        return;
      }

      // Multi-cell selection: place summary directly below (or to the right for single row)
      if (norm.minRow === norm.maxRow) {
        const targetCol = norm.maxCol + 1;
        if (targetCol < activeSheet.colCount) {
          const target = { row: norm.minRow, col: targetCol };
          const formula = `=${fnName}(${formatRef(norm.minRow, norm.minCol, norm.maxRow, norm.maxCol)})`;
          handleChangeSelection({ start: target, end: target });
          handleStartEdit(target, formula);
        } else {
          handleStartEdit(selection.start, `=${fnName}(`);
        }
        return;
      }

      const targetRow = norm.maxRow + 1;
      if (targetRow >= activeSheet.rowCount) {
        handleStartEdit(selection.start, `=${fnName}(`);
        return;
      }

      if (norm.minCol === norm.maxCol) {
        const target = { row: targetRow, col: norm.minCol };
        const formula = `=${fnName}(${formatRef(norm.minRow, norm.minCol, norm.maxRow, norm.maxCol)})`;
        handleChangeSelection({ start: target, end: target });
        handleStartEdit(target, formula);
        return;
      }

      const patches: CellPatch[] = [];
      for (let c = norm.minCol; c <= norm.maxCol; c++) {
        if (getCellLocker(activeSheet.id, targetRow, c)) continue;
        const k = cellKey(targetRow, c);
        const existing = activeSheet.cells[k];
        const formula = `=${fnName}(${formatRef(norm.minRow, c, norm.maxRow, c)})`;
        patches.push({ key: k, cell: { ...existing, raw: formula } });
      }
      if (patches.length > 0) {
        applyCellPatches(activeSheet.id, patches);
        handleChangeSelection({
          start: { row: targetRow, col: norm.minCol },
          end: { row: targetRow, col: norm.maxCol },
        });
        showToast(`已在第 ${targetRow + 1} 行自动填入 ${patches.length} 列 ${fnName} 公式`);
      }
    },
    [
      activeSheet,
      applyCellPatches,
      canEditActive,
      getCellLocker,
      handleChangeSelection,
      handleStartEdit,
      selection,
      showToast,
      workbook,
    ]
  );

  const handleSetColumnType = useCallback(
    (col: number, schema: ColumnSchema) => {
      if (!activeSheet || !canEditActive) return;

      // Clear per-cell numberFormat & decimals overrides in this column so column schema format applies cleanly
      const patches: CellPatch[] = [];
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        const [, cStr] = k.split(',');
        const c = Number(cStr);
        if (
          c === col &&
          cell.style &&
          (cell.style.numberFormat !== undefined || cell.style.decimals !== undefined)
        ) {
          const { numberFormat: _removedFmt, decimals: _removedDec, ...restStyle } = cell.style;
          patches.push({
            key: k,
            cell: {
              ...cell,
              style: Object.keys(restStyle).length > 0 ? restStyle : undefined,
            },
          });
        }
      }

      setColumnType(activeSheet.id, col, schema, patches);

      const colLabel = schema.title?.trim()
        ? `「${schema.title.trim()}」`
        : `第 ${colIndexToLetter(col)} 列`;
      const decSuffix =
        schema.decimals !== undefined ? ` · ${schema.decimals}位小数` : '';
      showToast(`已将${colLabel}配置为「${getColumnTypeLabel(schema.type)}${decSuffix}」`);
    },
    [activeSheet, canEditActive, setColumnType, showToast]
  );

  const handleChangeGroupBy = useCallback(
    (rules: GroupRule[]) => {
      if (!activeSheet || !canEditActive) return;
      setCollapsedGroups(new Set());
      setGroupBy(activeSheet.id, rules);
    },
    [activeSheet, canEditActive, setGroupBy]
  );

  const handleGroupByColumn = useCallback(
    (col: number) => {
      if (!activeSheet || !canEditActive) return;
      setCollapsedGroups(new Set());
      setGroupBy(activeSheet.id, [{ col, order: 'asc' }]);
      const colTitle =
        activeSheet.colTypes?.[col]?.title?.trim() || `第 ${colIndexToLetter(col)} 列`;
      showToast(`已按「${colTitle}」分组`);
    },
    [activeSheet, canEditActive, setGroupBy, showToast]
  );

  const handleToggleGroupCollapse = useCallback((groupKey: string) => {
    setCollapsedGroups((prev) => {
      const next = new Set(prev);
      if (next.has(groupKey)) next.delete(groupKey);
      else next.add(groupKey);
      return next;
    });
  }, []);

  const handleExpandAllGroups = useCallback(() => {
    setCollapsedGroups(new Set());
  }, []);

  const handleCollapseAllGroups = useCallback(() => {
    if (!workbook || !activeSheet) return;
    const ctx = createEvalContext(workbook);
    const { allGroupKeys } = buildDisplayRows(
      activeSheet,
      ctx,
      activeSheet.groupBy,
      new Set()
    );
    setCollapsedGroups(new Set(allGroupKeys));
  }, [activeSheet, workbook]);

  const handleAddRowInGroup = useCallback(
    (groupPathValues: { col: number; raw: string }[]) => {
      if (!activeSheet || !canEditActive) return;
      const nextRow = findNextEmptyRowIndex(activeSheet);
      const patches: CellPatch[] = [];
      const groupedColSet = new Set<number>();

      // Expand target group & any ancestor group keys
      setCollapsedGroups((prev) => {
        if (prev.size === 0) return prev;
        const next = new Set(prev);
        let acc = 'root';
        for (const item of groupPathValues) {
          acc = `${acc}|${item.col}:${item.raw}`;
          next.delete(acc);
        }
        return next;
      });

      for (const item of groupPathValues) {
        groupedColSet.add(item.col);
        if (item.raw !== '') {
          patches.push({
            key: cellKey(nextRow, item.col),
            cell: { raw: item.raw },
          });
        }
      }

      if (patches.length > 0) {
        applyCellPatches(activeSheet.id, patches);
      }

      let targetCol = 0;
      for (let c = 0; c < activeSheet.colCount; c++) {
        if (!groupedColSet.has(c)) {
          targetCol = c;
          break;
        }
      }

      const coord = { row: nextRow, col: targetCol };
      handleChangeSelection({ start: coord, end: coord });
      setScrollTarget(coord);
      handleStartEdit(coord, '');
    },
    [activeSheet, applyCellPatches, canEditActive, handleChangeSelection, handleStartEdit]
  );

  const handleApplyStyle = useCallback(
    (stylePatch: Partial<CellStyle>) => {
      if (!activeSheet || !canEditActive) return;
      const { minRow, maxRow, minCol, maxCol } = normalizeRange(selection);
      const patches: CellPatch[] = [];
      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          const k = cellKey(r, c);
          const existing = activeSheet.cells[k];
          const merged: Record<string, unknown> = {
            ...(existing?.style || {}),
            ...stylePatch,
          };
          const cleanStyle: CellStyle = {};
          for (const [prop, value] of Object.entries(merged)) {
            if (value !== undefined) {
              (cleanStyle as Record<string, unknown>)[prop] = value;
            }
          }
          const hasStyle = Object.keys(cleanStyle).length > 0;
          if (!existing && !hasStyle) continue;
          if (existing && !existing.raw && !existing.image && !hasStyle) {
            patches.push({ key: k, cell: null });
            continue;
          }
          patches.push({
            key: k,
            cell: {
              ...existing,
              raw: existing?.raw ?? '',
              style: hasStyle ? cleanStyle : undefined,
            },
          });
        }
      }
      if (patches.length > 0) {
        applyCellPatches(activeSheet.id, patches);
      }
    },
    [activeSheet, applyCellPatches, canEditActive, selection]
  );

  const handleChangeDecimals = useCallback(
    (decimals: number | undefined) => {
      if (!activeSheet || !canEditActive) return;
      if (decimals === undefined) {
        handleApplyStyle({ decimals: undefined });
        return;
      }
      const clamped = clampDecimals(decimals);
      const { minRow, maxRow, minCol, maxCol } = normalizeRange(selection);
      const patches: CellPatch[] = [];
      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          const k = cellKey(r, c);
          const existing = activeSheet.cells[k];
          const colSchema = activeSheet.colTypes?.[c];
          const curFormat = resolveEffectiveFormat(existing?.style?.numberFormat, colSchema);
          const nextStyle: CellStyle = {
            ...(existing?.style || {}),
            decimals: clamped,
          };
          if (curFormat === 'general') {
            nextStyle.numberFormat = 'number';
          }
          patches.push({
            key: k,
            cell: {
              ...existing,
              raw: existing?.raw ?? '',
              style: nextStyle,
            },
          });
        }
      }
      if (patches.length > 0) {
        applyCellPatches(activeSheet.id, patches);
      }
    },
    [activeSheet, applyCellPatches, canEditActive, handleApplyStyle, selection]
  );

  const handleStepDecimals = useCallback(
    (delta: 1 | -1) => {
      if (!activeSheet || !canEditActive || !workbook) return;
      const { minRow, maxRow, minCol, maxCol } = normalizeRange(selection);
      const ctx = createEvalContext(workbook);
      const patches: CellPatch[] = [];
      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          const k = cellKey(r, c);
          const existing = activeSheet.cells[k];
          const colSchema = activeSheet.colTypes?.[c];
          const curFormat = resolveEffectiveFormat(existing?.style?.numberFormat, colSchema);
          let baseDecimals = resolveEffectiveDecimals(existing?.style, colSchema, curFormat);
          if (baseDecimals === undefined) {
            const val = existing ? evaluateCell(ctx, activeSheet.id, r, c) : null;
            baseDecimals = inferNumberDecimals(val);
          }
          const nextDecimals = clampDecimals(baseDecimals + delta);
          const nextStyle: CellStyle = {
            ...(existing?.style || {}),
            decimals: nextDecimals,
          };
          if (curFormat === 'general') {
            nextStyle.numberFormat = 'number';
          }
          patches.push({
            key: k,
            cell: {
              ...existing,
              raw: existing?.raw ?? '',
              style: nextStyle,
            },
          });
        }
      }
      if (patches.length > 0) {
        applyCellPatches(activeSheet.id, patches);
      }
    },
    [activeSheet, applyCellPatches, canEditActive, selection, workbook]
  );

  const handleClearFormatting = useCallback(() => {
    if (!activeSheet || !canEditActive) return;
    const { minRow, maxRow, minCol, maxCol } = normalizeRange(selection);
    const patches: CellPatch[] = [];
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const k = cellKey(r, c);
        const existing = activeSheet.cells[k];
        if (!existing) continue;
        if (existing.raw === '') {
          patches.push({ key: k, cell: null });
        } else {
          patches.push({ key: k, cell: { raw: existing.raw } });
        }
      }
    }
    if (patches.length > 0) applyCellPatches(activeSheet.id, patches);
  }, [activeSheet, applyCellPatches, canEditActive, selection]);

  const handleUploadImageToCell = useCallback(
    async (coord: CellCoord, file: File) => {
      if (!activeSheet) return;
      if (!canEditActive) {
        showToast('当前工作表为只读权限，不可上传图片');
        return;
      }
      const locker = getCellLocker(activeSheet.id, coord.row, coord.col);
      if (locker) {
        handleBlockedEdit(locker, coord);
        return;
      }
      showToast('正在上传图片...');
      try {
        const image = await uploadSpreadsheetImage(file, authSession?.token);
        const k = cellKey(coord.row, coord.col);
        const existing = activeSheet.cells[k];
        applyCellPatches(activeSheet.id, [
          {
            key: k,
            cell: {
              ...existing,
              raw: `[图片] ${image.name}`,
              image,
            },
          },
        ]);
        if ((activeSheet.rowHeights[coord.row] ?? 28) < 44) {
          resizeSheet(activeSheet.id, undefined, { [coord.row]: 48 });
        }
        showToast(`已上传图片到 ${colIndexToLetter(coord.col)}${coord.row + 1}`);
      } catch (err) {
        showToast(err instanceof Error ? err.message : '图片上传失败');
      }
    },
    [activeSheet, applyCellPatches, authSession?.token, canEditActive, getCellLocker, handleBlockedEdit, resizeSheet, showToast]
  );

  const handleSortColumn = useCallback(
    (direction: 'asc' | 'desc', targetCol?: number) => {
      if (!workbook || !activeSheet || !canEditActive) return;
      const sortCol = targetCol ?? selection.start.col;
      const ctx = createEvalContext(workbook);

      const startRow = 0;
      let maxDataCol = 0;
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        if (cell?.raw === '') continue;
        const [, cStr] = k.split(',');
        const c = Number(cStr);
        if (c > maxDataCol) maxDataCol = c;
      }

      const isSummaryRow = (r: number): boolean => {
        const firstLabel = (activeSheet.cells[cellKey(r, 0)]?.raw || '').trim();
        if (/^(合计|总计|汇总|小计|.*合计|total|subtotal)$/i.test(firstLabel)) {
          return true;
        }
        for (let c = 0; c <= maxDataCol; c++) {
          const raw = (activeSheet.cells[cellKey(r, c)]?.raw || '').trim();
          if (/^=\s*(SUM|AVERAGE|COUNT|COUNTA|COUNTIF|MAX|MIN)\s*\([^)]*:/i.test(raw)) {
            return true;
          }
        }
        return false;
      };

      const hasRowContent = (r: number): boolean => {
        for (let c = 0; c <= maxDataCol; c++) {
          const raw = activeSheet.cells[cellKey(r, c)]?.raw;
          if (raw !== undefined && raw !== '') return true;
        }
        return false;
      };

      // Locate contiguous data table starting at startRow (skip leading blanks, stop before blank or summary row)
      let firstDataRow = startRow;
      while (firstDataRow < activeSheet.rowCount && !hasRowContent(firstDataRow)) {
        firstDataRow += 1;
      }

      const tableRows: number[] = [];
      for (let r = firstDataRow; r < activeSheet.rowCount; r++) {
        if (!hasRowContent(r) || isSummaryRow(r)) break;
        tableRows.push(r);
      }

      if (tableRows.length < 2) {
        showToast('当前可排序数据行不足');
        return;
      }

      const lastTableRow = tableRows[tableRows.length - 1];
      const rowEntries: {
        origRow: number;
        sortVal: number | string | boolean | null;
        rowCells: Record<number, CellData>;
      }[] = [];

      for (const r of tableRows) {
        const rowCells: Record<number, CellData> = {};
        for (let c = 0; c <= maxDataCol; c++) {
          const cell = activeSheet.cells[cellKey(r, c)];
          if (cell) rowCells[c] = cell;
        }
        rowEntries.push({
          origRow: r,
          sortVal: evaluateCell(ctx, activeSheet.id, r, sortCol),
          rowCells,
        });
      }

      rowEntries.sort((a, b) => {
        const va = a.sortVal;
        const vb = b.sortVal;
        const emptyA = va === null || va === undefined || String(va).trim() === '';
        const emptyB = vb === null || vb === undefined || String(vb).trim() === '';
        if (emptyA && emptyB) return 0;
        if (emptyA) return 1;
        if (emptyB) return -1;

        let cmp = 0;
        if (typeof va === 'number' && typeof vb === 'number') {
          cmp = va - vb;
        } else if (typeof va === 'boolean' && typeof vb === 'boolean') {
          cmp = Number(va) - Number(vb);
        } else {
          cmp = String(va).localeCompare(String(vb), 'zh-CN', {
            numeric: true,
            sensitivity: 'base',
          });
        }
        return direction === 'asc' ? cmp : -cmp;
      });

      const nextCells: Record<string, CellData> = {};
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        const [rStr] = k.split(',');
        const r = Number(rStr);
        if (r < firstDataRow || r > lastTableRow) {
          nextCells[k] = cell;
        }
      }
      rowEntries.forEach((entry, idx) => {
        const targetRow = firstDataRow + idx;
        const rowDelta = targetRow - entry.origRow;
        for (const [cStr, cell] of Object.entries(entry.rowCells)) {
          const c = Number(cStr);
          const raw = cell.raw.startsWith('=')
            ? shiftFormulaReferences(cell.raw, rowDelta, 0)
            : cell.raw;
          nextCells[cellKey(targetRow, c)] = { ...cell, raw };
        }
      });

      replaceSheet({ ...activeSheet, cells: nextCells });
      setSortStateBySheet((prev) => ({
        ...prev,
        [activeSheet.id]: { col: sortCol, direction },
      }));
      const colTitle =
        activeSheet.colTypes?.[sortCol]?.title?.trim() || `第 ${colIndexToLetter(sortCol)} 列`;
      showToast(`已按「${colTitle}」${direction === 'asc' ? '升序' : '降序'}排列`);
    },
    [activeSheet, canEditActive, replaceSheet, selection.start.col, showToast, workbook]
  );

  const handleInsertRow = useCallback(
    (atRow: number) => {
      if (!activeSheet || !canEditActive) return;
      const nextCells: Record<string, CellData> = {};
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        const [rStr, cStr] = k.split(',');
        const r = Number(rStr);
        const c = Number(cStr);
        if (r >= atRow) {
          nextCells[cellKey(r + 1, c)] = cell;
        } else {
          nextCells[k] = cell;
        }
      }
      replaceSheet({
        ...activeSheet,
        rowCount: activeSheet.rowCount + 1,
        cells: nextCells,
      });
    },
    [activeSheet, canEditActive, replaceSheet]
  );

  const handleDeleteRow = useCallback(
    (atRow: number) => {
      if (!activeSheet || !canEditActive || activeSheet.rowCount <= 5) return;
      const nextCells: Record<string, CellData> = {};
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        const [rStr, cStr] = k.split(',');
        const r = Number(rStr);
        const c = Number(cStr);
        if (r === atRow) continue;
        if (r > atRow) {
          nextCells[cellKey(r - 1, c)] = cell;
        } else {
          nextCells[k] = cell;
        }
      }
      replaceSheet({
        ...activeSheet,
        rowCount: activeSheet.rowCount - 1,
        cells: nextCells,
      });
    },
    [activeSheet, canEditActive, replaceSheet]
  );

  const handleInsertCol = useCallback(
    (atCol: number) => {
      if (!activeSheet || !canEditActive) return;
      const nextCells: Record<string, CellData> = {};
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        const [rStr, cStr] = k.split(',');
        const r = Number(rStr);
        const c = Number(cStr);
        if (c >= atCol) {
          nextCells[cellKey(r, c + 1)] = cell;
        } else {
          nextCells[k] = cell;
        }
      }
      const nextColTypes: Record<number, ColumnSchema> = {};
      for (const [cStr, schema] of Object.entries(activeSheet.colTypes || {})) {
        const c = Number(cStr);
        nextColTypes[c >= atCol ? c + 1 : c] = schema;
      }
      const nextColWidths: Record<number, number> = {};
      for (const [cStr, width] of Object.entries(activeSheet.colWidths || {})) {
        const c = Number(cStr);
        nextColWidths[c >= atCol ? c + 1 : c] = width;
      }
      replaceSheet({
        ...activeSheet,
        colCount: activeSheet.colCount + 1,
        colTypes: nextColTypes,
        colWidths: nextColWidths,
        cells: nextCells,
      });
    },
    [activeSheet, canEditActive, replaceSheet]
  );

  const handleDeleteCol = useCallback(
    (atCol: number) => {
      if (!activeSheet || !canEditActive || activeSheet.colCount <= 3) return;
      const nextCells: Record<string, CellData> = {};
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        const [rStr, cStr] = k.split(',');
        const r = Number(rStr);
        const c = Number(cStr);
        if (c === atCol) continue;
        if (c > atCol) {
          nextCells[cellKey(r, c - 1)] = cell;
        } else {
          nextCells[k] = cell;
        }
      }
      const nextColTypes: Record<number, ColumnSchema> = {};
      for (const [cStr, schema] of Object.entries(activeSheet.colTypes || {})) {
        const c = Number(cStr);
        if (c === atCol) continue;
        nextColTypes[c > atCol ? c - 1 : c] = schema;
      }
      const nextColWidths: Record<number, number> = {};
      for (const [cStr, width] of Object.entries(activeSheet.colWidths || {})) {
        const c = Number(cStr);
        if (c === atCol) continue;
        nextColWidths[c > atCol ? c - 1 : c] = width;
      }
      replaceSheet({
        ...activeSheet,
        colCount: activeSheet.colCount - 1,
        colTypes: nextColTypes,
        colWidths: nextColWidths,
        cells: nextCells,
      });
    },
    [activeSheet, canEditActive, replaceSheet]
  );

  const handleNavigateAddress = useCallback(
    (addr: string) => {
      if (!activeSheet) return;
      const coord = parseCellAddress(addr);
      if (!coord) return;
      const clampedRow = Math.min(activeSheet.rowCount - 1, Math.max(0, coord.row));
      const clampedCol = Math.min(activeSheet.colCount - 1, Math.max(0, coord.col));
      handleChangeSelection({
        start: { row: clampedRow, col: clampedCol },
        end: { row: clampedRow, col: clampedCol },
      });
      setScrollTarget({ row: clampedRow, col: clampedCol });
    },
    [activeSheet, handleChangeSelection]
  );

  const handleJumpToCollaborator = useCallback(
    (collab: Collaborator) => {
      if (!workbook) return;
      if (collab.sheetId !== activeSheet?.id) {
        setActiveSheetId(collab.sheetId);
      }
      if (collab.selection) {
        setScrollTarget(collab.selection.start);
        showToast(`已定位到 ${collab.name} 的光标位置`);
      }
    },
    [activeSheet?.id, showToast, workbook]
  );

  const handleToggleFollowCollaborator = useCallback(
    (clientId: string) => {
      if (followingClientId === clientId) {
        setFollowingClientId(null);
        showToast('已退出跟随视角');
        return;
      }
      const target = collaborators.find((c) => c.clientId === clientId);
      setFollowingClientId(clientId);
      if (target) {
        showToast(`已开启跟随 ${target.name} 的实时视角`);
        if (target.sheetId !== activeSheet?.id) {
          setActiveSheetId(target.sheetId);
        }
        if (target.selection) {
          setScrollTarget(target.selection.start);
        }
      }
    },
    [activeSheet?.id, collaborators, followingClientId, showToast]
  );

  // Follow Mode live viewport sync
  useEffect(() => {
    if (!followingClientId || !workbook) return;
    const target = collaborators.find((c) => c.clientId === followingClientId);
    if (!target) {
      setFollowingClientId(null);
      showToast('被跟随的协作者已离开，已自动退出跟随');
      return;
    }
    if (target.sheetId && target.sheetId !== activeSheet?.id) {
      setActiveSheetId(target.sheetId);
    }
    if (target.selection) {
      setScrollTarget(target.selection.start);
    }
  }, [activeSheet?.id, collaborators, followingClientId, showToast, workbook]);

  const handleJumpToActivityCell = useCallback(
    (sheetId: string, cellKeyStr: string) => {
      if (!workbook) return;
      const [rStr, cStr] = cellKeyStr.split(',');
      const row = Number(rStr);
      const col = Number(cStr);
      if (!Number.isFinite(row) || !Number.isFinite(col)) return;
      if (sheetId !== activeSheet?.id) {
        setActiveSheetId(sheetId);
      }
      const coord = { row, col };
      setSelection({ start: coord, end: coord });
      setScrollTarget(coord);
    },
    [activeSheet?.id, workbook]
  );

  const handleAddSheet = useCallback(() => {
    if (!workbook) return;
    const newSheet = createEmptySheet(
      `sheet-${Date.now().toString(36)}`,
      `工作表${workbook.sheets.length + 1}`
    );
    addSheet(newSheet);
    handleSelectSheet(newSheet.id);
  }, [addSheet, handleSelectSheet, workbook]);

  const handleDuplicateSheet = useCallback(
    (sheetId: string) => {
      if (!workbook) return;
      const source = workbook.sheets.find((s) => s.id === sheetId);
      if (!source) return;
      const cloned: SheetData = {
        ...structuredClone(source),
        id: `sheet-${Date.now().toString(36)}`,
        name: `${source.name} (副本)`.slice(0, 30),
      };
      addSheet(cloned);
      handleSelectSheet(cloned.id);
      showToast(`已复制工作表「${source.name}」`);
    },
    [addSheet, handleSelectSheet, showToast, workbook]
  );

  const handleImportFile = useCallback(
    async (file: File) => {
      try {
        const imported = await importFileToSheet(file);
        addSheet(imported);
        handleSelectSheet(imported.id);
        showToast(`已导入工作表「${imported.name}」`);
      } catch {
        showToast('导入文件失败，请检查是否为有效的 XLSX 或 CSV 文件');
      }
    },
    [addSheet, handleSelectSheet, showToast]
  );

  // Find & Replace handlers
  const handleFindNext = useCallback(
    (query: string): boolean => {
      if (!activeSheet || !query) return false;
      const q = query.toLowerCase();
      const total = activeSheet.rowCount * activeSheet.colCount;
      const startIndex = selection.start.row * activeSheet.colCount + selection.start.col + 1;

      for (let offset = 0; offset < total; offset++) {
        const idx = (startIndex + offset) % total;
        const r = Math.floor(idx / activeSheet.colCount);
        const c = idx % activeSheet.colCount;
        const cell = activeSheet.cells[cellKey(r, c)];
        if (cell && cell.raw.toLowerCase().includes(q)) {
          handleChangeSelection({ start: { row: r, col: c }, end: { row: r, col: c } });
          setScrollTarget({ row: r, col: c });
          return true;
        }
      }
      return false;
    },
    [activeSheet, handleChangeSelection, selection.start]
  );

  const handleReplaceOne = useCallback(
    (query: string, replacement: string): boolean => {
      if (!activeSheet || !canEditActive || !query) return false;
      const k = cellKey(selection.start.row, selection.start.col);
      const current = activeSheet.cells[k];
      if (current && current.raw.toLowerCase().includes(query.toLowerCase())) {
        const nextRaw = current.raw.replace(new RegExp(escapeRegExp(query), 'gi'), replacement);
        applyCellPatches(activeSheet.id, [{ key: k, cell: { ...current, raw: nextRaw } }]);
        return true;
      }
      return handleFindNext(query);
    },
    [activeSheet, applyCellPatches, canEditActive, handleFindNext, selection.start]
  );

  const handleReplaceAll = useCallback(
    (query: string, replacement: string): number => {
      if (!activeSheet || !canEditActive || !query) return 0;
      const regex = new RegExp(escapeRegExp(query), 'gi');
      const patches: CellPatch[] = [];
      for (const [k, cell] of Object.entries(activeSheet.cells)) {
        if (cell.raw.toLowerCase().includes(query.toLowerCase())) {
          patches.push({
            key: k,
            cell: { ...cell, raw: cell.raw.replace(regex, replacement) },
          });
        }
      }
      if (patches.length > 0) {
        applyCellPatches(activeSheet.id, patches);
      }
      return patches.length;
    },
    [activeSheet, applyCellPatches, canEditActive]
  );

  // Live selection statistics
  const selectionStats = useMemo(() => {
    if (!workbook || !activeSheet || !canViewActive) {
      return { count: 0, numericCount: 0, sum: 0, average: null, min: null, max: null };
    }
    const ctx = createEvalContext(workbook);
    return computeSelectionStats(ctx, activeSheet.id, selection);
  }, [workbook, activeSheet, canViewActive, selection]);

  const editingCollaboratorOnActiveCell = useMemo(() => {
    if (!activeSheet) return undefined;
    return collaborators.find(
      (c) =>
        c.clientId !== selfClientId &&
        c.sheetId === activeSheet.id &&
        c.editingCell &&
        c.editingCell.row === selection.start.row &&
        c.editingCell.col === selection.start.col
    );
  }, [activeSheet, collaborators, selection.start, selfClientId]);

  const handleSaveSheetPermission = useCallback(
    (sheetId: string, permission: SheetPermission) => {
      updateSheetPermission(sheetId, permission);
      const targetName = workbook?.sheets.find((s) => s.id === sheetId)?.name || '工作表';
      showToast(`已更新「${targetName}」的数据权限配置`);
    },
    [showToast, updateSheetPermission, workbook?.sheets]
  );

  const allComments = workbook?.comments || [];
  const allActivities = workbook?.activities || [];
  const allVersions = workbook?.versions || [];

  const canEditAnySheet = useMemo(() => {
    if (!workbook) return false;
    return workbook.sheets.some((s) => canEditSheet(resolveSheetRole(workbook, s, selfUserId)));
  }, [workbook, selfUserId]);

  const canRestoreVersions = useMemo(() => {
    if (!workbook) return false;
    if (!workbook.ownerId || workbook.ownerId === selfUserId) return true;
    return workbook.sheets.every((s) => canEditSheet(resolveSheetRole(workbook, s, selfUserId)));
  }, [workbook, selfUserId]);

  const openCommentCount = useMemo(
    () => allComments.filter((c) => !c.resolved).length,
    [allComments]
  );

  const commentCountsByCell = useMemo(() => {
    if (!activeSheet) return {};
    const map: Record<string, { open: number; total: number }> = {};
    for (const c of allComments) {
      if (c.sheetId !== activeSheet.id) continue;
      if (!map[c.cellKey]) map[c.cellKey] = { open: 0, total: 0 };
      map[c.cellKey].total += 1;
      if (!c.resolved) map[c.cellKey].open += 1;
    }
    return map;
  }, [activeSheet, allComments]);

  const commentsByCell = useMemo(() => {
    if (!activeSheet) return {};
    const map: Record<string, CellComment[]> = {};
    for (const c of allComments) {
      if (c.sheetId !== activeSheet.id) continue;
      if (!map[c.cellKey]) map[c.cellKey] = [];
      map[c.cellKey].push(c);
    }
    return map;
  }, [activeSheet, allComments]);

  const unreadActivityCount = useMemo(() => {
    if (activityDrawerOpen || allActivities.length === 0) return 0;
    if (!lastSeenActivityId) return Math.min(allActivities.length, 9);
    const idx = allActivities.findIndex((a) => a.id === lastSeenActivityId);
    return idx === -1 ? allActivities.length : idx;
  }, [activityDrawerOpen, allActivities, lastSeenActivityId]);

  useEffect(() => {
    if (activityDrawerOpen && allActivities.length > 0) {
      setLastSeenActivityId(allActivities[0].id);
    }
  }, [activityDrawerOpen, allActivities]);

  const activeCellCommentCount = activeSheet
    ? commentCountsByCell[activeKey]?.open ?? 0
    : 0;

  const commentTargetSheet = commentTarget
    ? workbook?.sheets.find((s) => s.id === commentTarget.sheetId) || null
    : null;
  const commentTargetKey = commentTarget ? cellKey(commentTarget.row, commentTarget.col) : '';
  const commentTargetComments = useMemo(() => {
    if (!commentTarget) return [];
    return allComments.filter(
      (c) => c.sheetId === commentTarget.sheetId && c.cellKey === commentTargetKey
    );
  }, [allComments, commentTarget, commentTargetKey]);

  if (!authSession) {
    return (
      <>
        <LoginPage
          docId={docId}
          initialNotice={authNotice}
          onAuthenticated={(session) => {
            setAuthNotice(null);
            setAuthSession(session);
          }}
        />
        <GlobalTooltipLayer />
      </>
    );
  }

  if (!workbook || !activeSheet) {
    return (
      <div className="h-screen w-screen flex flex-col bg-white">
        <div className="h-12 border-b border-slate-200 px-4 flex items-center justify-between">
          <div className="h-5 w-44 bg-slate-100 rounded animate-pulse" />
          <div className="h-7 w-32 bg-slate-100 rounded animate-pulse" />
        </div>
        <div className="h-10 bg-slate-50 border-b border-slate-200" />
        <div className="h-9 bg-white border-b border-slate-200" />
        <div className="flex-1 p-4 space-y-2">
          {Array.from({ length: 12 }).map((_, i) => (
            <div key={i} className="h-7 bg-slate-50 rounded animate-pulse" />
          ))}
        </div>
      </div>
    );
  }

  return (
    <div className="h-screen w-screen flex flex-col overflow-hidden bg-white text-slate-900">
      <TopHeader
        docId={docId}
        title={workbook.title}
        sheets={workbook.sheets}
        collaborators={collaborators}
        selfClientId={selfClientId}
        connectionState={connectionState}
        userName={userName}
        followingClientId={followingClientId}
        unreadActivityCount={unreadActivityCount}
        openCommentCount={openCommentCount}
        canExportActiveSheet={canExportActive}
        activePermissionLabel={getSheetPermissionLabel(activeSheet.permission)}
        isActivePermissionRestricted={Boolean(
          activeSheet.permission && activeSheet.permission.mode !== 'all_edit'
        )}
        workbooksOpen={drawerOpen}
        onRenameWorkbook={renameWorkbook}
        onRenameSelf={renameSelf}
        onOpenWorkbooks={() => setDrawerOpen((v) => !v)}
        onJumpToCollaborator={handleJumpToCollaborator}
        onToggleFollowCollaborator={handleToggleFollowCollaborator}
        onOpenActivityDrawer={(tab = 'activity') => {
          setActivityDrawerTab(tab);
          setActivityDrawerOpen(true);
        }}
        onOpenPermissions={() => setPermissionModalSheetId(activeSheet.id)}
        onExportXlsx={() => {
          const exportableSheets = workbook.sheets.filter((s) =>
            canExportSheet(s, resolveSheetRole(workbook, s, selfUserId))
          );
          if (exportableSheets.length === 0) {
            showToast('当前没有可导出的工作表权限');
            return;
          }
          exportWorkbookToXlsx({ ...workbook, sheets: exportableSheets });
          showToast('已导出可访问工作表的 Excel (.xlsx) 文件');
        }}
        onExportCsv={() => {
          if (!canExportActive) {
            showToast('当前工作表禁止只读成员导出数据');
            return;
          }
          exportSheetToCsv(workbook, activeSheet.id);
          showToast('已导出当前工作表 CSV');
        }}
        onImportFile={handleImportFile}
        onLogout={handleLogout}
      />

      <div className="flex-1 flex min-h-0 overflow-hidden">
        <WorkbookDrawer
          open={drawerOpen}
          authToken={authSession.token}
          currentDocId={docId}
          currentTitle={workbook.title}
          selfUserId={selfUserId}
          userName={userName}
          onClose={() => setDrawerOpen(false)}
          onSelectDoc={handleSelectDoc}
        />

        <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
          <FormatToolbar
        activeStyle={activeStyle}
        effectiveNumberFormat={effectiveNumberFormat}
        effectiveDecimals={effectiveDecimals}
        canUndo={canUndo}
        canRedo={canRedo}
        groupCount={activeSheet.groupBy?.length ?? 0}
        readOnly={!canEditActive || !canViewActive}
        onUndo={undo}
        onRedo={redo}
        onApplyStyle={handleApplyStyle}
        onChangeDecimals={handleChangeDecimals}
        onStepDecimals={handleStepDecimals}
        onClearFormatting={handleClearFormatting}
        onSortColumn={handleSortColumn}
        onOpenGroupPopover={() => setGroupPopoverOpen((v) => !v)}
        onOpenRowHeight={() => {
          if (!canEditActive) return;
          const norm = normalizeRange(selection);
          const rows: number[] = [];
          for (let r = norm.minRow; r <= norm.maxRow; r++) {
            rows.push(r);
          }
          setRowHeightModalRows(rows);
        }}
        onUploadImage={(file) => {
          void handleUploadImageToCell(selection.start, file);
        }}
        onOpenFindReplace={() => setFindOpen(true)}
      />

      {canViewActive && (
        <FormulaBar
          addressLabel={formatRangeLabel(selection)}
          rawValue={formulaBarValue}
          editingCollaborator={editingCollaboratorOnActiveCell}
          lastUpdatedBy={activeCell?.updatedBy}
          lastUpdatedAt={activeCell?.updatedAt}
          activeCellCommentCount={activeCellCommentCount}
          readOnlySheet={!canEditActive}
          onOpenCellComment={() =>
            setCommentTarget({
              sheetId: activeSheet.id,
              row: selection.start.row,
              col: selection.start.col,
            })
          }
          onNavigateAddress={handleNavigateAddress}
          onChangeFormula={handleFormulaBarChange}
          onCommitFormula={handleFormulaBarCommit}
          onCancelFormula={handleCancelEdit}
          onInsertQuickFormula={(template) => {
            const match = template.match(/^=(SUM|AVERAGE|COUNT|MAX|MIN)\($/i);
            const norm = normalizeRange(selection);
            const isMulti = norm.minRow !== norm.maxRow || norm.minCol !== norm.maxCol;
            if (!editingCell && isMulti && match) {
              handleAutoFormula(match[1].toUpperCase() as AutoFormulaFn);
              return;
            }
            handleStartEdit(selection.start, template);
          }}
          onAutoFormula={handleAutoFormula}
        />
      )}

      {canViewActive && !canEditActive && (
        <div className="h-7 bg-amber-50/90 border-b border-amber-200 px-3 flex items-center justify-between text-xs text-amber-900 shrink-0 select-none">
          <div className="flex items-center gap-1.5">
            <Lock className="w-3.5 h-3.5 text-amber-600 shrink-0" />
            <span>
              当前工作表「{activeSheet.name}」对您设为<strong>仅查看</strong>权限，不可修改单元格内容或表结构
            </span>
          </div>
          <button
            type="button"
            onClick={() => setPermissionModalSheetId(activeSheet.id)}
            className="text-amber-800 hover:underline font-medium flex items-center gap-1 cursor-pointer shrink-0"
          >
            <Shield className="w-3 h-3" />
            <span>查看权限详情</span>
          </button>
        </div>
      )}

      {!canViewActive ? (
        <div className="flex-1 bg-slate-50/70 flex items-center justify-center p-6">
          <div className="max-w-md w-full bg-white border border-slate-200 rounded-xl shadow-sm p-6 text-center space-y-3">
            <div className="w-11 h-11 rounded-full bg-red-50 text-red-600 flex items-center justify-center mx-auto">
              <EyeOff className="w-5 h-5" />
            </div>
            <h2 className="text-base font-semibold text-slate-900">
              无权查看工作表「{activeSheet.name}」
            </h2>
            <p className="text-xs text-slate-500 leading-relaxed">
              工作表所有者「{workbook.ownerName || '创建者'}」已开启细粒度数据权限控制，该工作表的数据内容已对您隐藏。
            </p>
            <div className="pt-2 flex flex-wrap items-center justify-center gap-2">
              {workbook.sheets
                .filter((s) => canViewSheet(resolveSheetRole(workbook, s, selfUserId)))
                .map((s) => (
                  <button
                    key={s.id}
                    type="button"
                    onClick={() => handleSelectSheet(s.id)}
                    className="h-8 px-3 text-xs font-medium bg-emerald-700 hover:bg-emerald-800 text-white rounded-md transition-colors cursor-pointer"
                  >
                    切换到「{s.name}」
                  </button>
                ))}
              <button
                type="button"
                onClick={() => setPermissionModalSheetId(activeSheet.id)}
                className="h-8 px-3 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md transition-colors cursor-pointer"
              >
                查看权限说明
              </button>
            </div>
          </div>
        </div>
      ) : (
        <SpreadsheetGrid
          workbook={workbook}
          sheet={activeSheet}
          selection={selection}
          collaborators={collaborators}
          selfClientId={selfClientId}
          editingCell={editingCell}
          editDraft={editDraft}
          onChangeSelection={handleChangeSelection}
          onStartEdit={handleStartEdit}
          onChangeEditDraft={handleChangeEditDraft}
          onCommitEdit={handleCommitEdit}
          onCancelEdit={handleCancelEdit}
          onApplyPatches={(patches) => applyCellPatches(activeSheet.id, patches)}
          onResizeSheet={(cw, rh) => resizeSheet(activeSheet.id, cw, rh)}
          onSetColumnType={handleSetColumnType}
          collapsedGroups={collapsedGroups}
          onToggleGroupCollapse={handleToggleGroupCollapse}
          onGroupByColumn={handleGroupByColumn}
          onAddRowInGroup={handleAddRowInGroup}
          onInsertRow={handleInsertRow}
          onDeleteRow={handleDeleteRow}
          onInsertCol={handleInsertCol}
          onDeleteCol={handleDeleteCol}
          onApplyStyle={handleApplyStyle}
          onUndo={undo}
          onRedo={redo}
          onOpenFindReplace={() => setFindOpen(true)}
          recentlyUpdatedCells={recentlyUpdatedCells}
          commentCountsByCell={commentCountsByCell}
          commentsByCell={commentsByCell}
          onOpenCellComment={(coord) =>
            setCommentTarget({
              sheetId: activeSheet.id,
              row: coord.row,
              col: coord.col,
            })
          }
          onOpenRowHeight={(rows) => {
            if (!canEditActive) return;
            setRowHeightModalRows(rows);
          }}
          onBlockedEdit={handleBlockedEdit}
          readOnly={!canEditActive}
          canCopy={canExportActive}
          onReadOnlyAction={(reason) =>
            showToast(reason || '当前工作表为只读权限，不可编辑')
          }
          sortState={sortStateBySheet[activeSheet.id] || null}
          onSortColumn={handleSortColumn}
          onUploadImageToCell={(coord, file) => {
            void handleUploadImageToCell(coord, file);
          }}
          scrollTarget={scrollTarget}
          onClearScrollTarget={() => setScrollTarget(null)}
        />
      )}

      <SheetTabsBar
        sheets={workbook.sheets}
        activeSheetId={activeSheet.id}
        workbookOwnerId={workbook.ownerId}
        selfUserId={selfUserId}
        stats={selectionStats}
        onSelectSheet={handleSelectSheet}
        onAddSheet={handleAddSheet}
        onDuplicateSheet={handleDuplicateSheet}
        onRenameSheet={renameSheet}
        onDeleteSheet={(id) => {
          const targetName = workbook.sheets.find((s) => s.id === id)?.name;
          deleteSheet(id);
          if (targetName) showToast(`已删除工作表「${targetName}」`);
        }}
        onReorderSheets={reorderSheets}
      />
        </div>
      </div>

      <FindReplaceModal
        open={findOpen}
        readOnly={!canEditActive}
        onClose={() => setFindOpen(false)}
        onFindNext={handleFindNext}
        onReplaceOne={handleReplaceOne}
        onReplaceAll={handleReplaceAll}
      />

      <RowHeightModal
        open={Boolean(rowHeightModalRows && rowHeightModalRows.length > 0)}
        rows={rowHeightModalRows || []}
        currentHeights={(rowHeightModalRows || []).map(
          (r) => activeSheet.rowHeights[r] ?? 30
        )}
        onApply={(heightPx) => {
          if (!rowHeightModalRows || rowHeightModalRows.length === 0) return;
          const patch: Record<number, number> = {};
          for (const r of rowHeightModalRows) {
            patch[r] = heightPx;
          }
          resizeSheet(activeSheet.id, undefined, patch);
          if (rowHeightModalRows.length === 1) {
            showToast(`已将第 ${rowHeightModalRows[0] + 1} 行行高设为 ${heightPx}px`);
          } else {
            showToast(`已将选中的 ${rowHeightModalRows.length} 行行高设为 ${heightPx}px`);
          }
        }}
        onClose={() => setRowHeightModalRows(null)}
      />

      <GroupConfigPopover
        open={groupPopoverOpen}
        sheet={activeSheet}
        groupBy={activeSheet.groupBy || []}
        onChangeGroupBy={handleChangeGroupBy}
        onExpandAll={handleExpandAllGroups}
        onCollapseAll={handleCollapseAllGroups}
        onClose={() => setGroupPopoverOpen(false)}
      />

      <SheetPermissionModal
        open={Boolean(permissionModalSheetId)}
        sheets={workbook.sheets}
        initialSheetId={permissionModalSheetId || activeSheet.id}
        ownerId={workbook.ownerId}
        ownerName={workbook.ownerName}
        selfUserId={selfUserId}
        collaborators={collaborators}
        onSavePermission={handleSaveSheetPermission}
        onClose={() => setPermissionModalSheetId(null)}
      />

      <CollabActivityDrawer
        open={activityDrawerOpen}
        initialTab={activityDrawerTab}
        activities={allActivities}
        versions={allVersions}
        currentRevision={workbook.revision}
        comments={allComments}
        sheets={workbook.sheets}
        currentUserId={selfUserId}
        canEditAnySheet={canEditAnySheet}
        canRestoreVersions={canRestoreVersions}
        onJumpToCell={handleJumpToActivityCell}
        onResolveComment={resolveComment}
        onDeleteComment={deleteComment}
        onCreateVersion={(label) => {
          createVersion(label);
          showToast('已保存当前工作簿版本快照');
        }}
        onPreviewVersion={(versionId) => setPreviewVersionId(versionId)}
        onRestoreVersion={(versionId) => restoreVersion(versionId)}
        onClose={() => setActivityDrawerOpen(false)}
      />

      <VersionPreviewModal
        open={Boolean(previewVersionId)}
        authToken={authSession.token}
        docId={docId}
        versionId={previewVersionId}
        userId={selfUserId}
        currentWorkbook={workbook}
        canRestore={canRestoreVersions}
        onRestoreVersion={(versionId) => restoreVersion(versionId)}
        onClose={() => setPreviewVersionId(null)}
      />

      {commentTarget &&
        commentTargetSheet &&
        canViewSheet(resolveSheetRole(workbook, commentTargetSheet, selfUserId)) && (
          <CellCommentPopover
            open={Boolean(commentTarget)}
            sheetId={commentTarget.sheetId}
            sheetName={commentTargetSheet.name}
            row={commentTarget.row}
            col={commentTarget.col}
            columnTitle={commentTargetSheet.colTypes?.[commentTarget.col]?.title?.trim()}
            comments={commentTargetComments}
            collaborators={collaborators}
            currentUserId={selfUserId}
            lastUpdatedBy={commentTargetSheet.cells[commentTargetKey]?.updatedBy}
            lastUpdatedAt={commentTargetSheet.cells[commentTargetKey]?.updatedAt}
            onAddComment={(content, mentions) =>
              addComment(commentTarget.sheetId, commentTargetKey, content, mentions)
            }
            onResolveComment={resolveComment}
            onDeleteComment={deleteComment}
            onClose={() => setCommentTarget(null)}
          />
        )}

      {toast && (
        <div className="fixed bottom-12 left-1/2 -translate-x-1/2 px-3.5 py-2 bg-slate-900 text-white text-xs font-medium rounded-md shadow-lg z-50 pointer-events-none">
          {toast}
        </div>
      )}

      <GlobalTooltipLayer />
    </div>
  );
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
