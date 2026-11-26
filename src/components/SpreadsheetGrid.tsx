import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowDownZA,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ArrowUpAZ,
  ArrowUpDown,
  Check,
  ChevronDown,
  ChevronRight,
  Clipboard,
  Copy,
  Download,
  ExternalLink,
  ImagePlus,
  Layers,
  Lock,
  Mail,
  MapPin,
  MessageSquare,
  MoveVertical,
  Phone,
  Plus,
  RotateCcw,
  ScanBarcode,
  Scissors,
  SlidersHorizontal,
  Trash2,
  X,
} from 'lucide-react';
import type {
  CellComment,
  CellCoord,
  CellData,
  CellImage,
  CellPatch,
  CellStyle,
  Collaborator,
  ColumnSchema,
  SelectionRange,
  SheetData,
  WorkbookData,
} from '../types/spreadsheet';
import {
  cellKey,
  colIndexToLetter,
  createEvalContext,
  evaluateCell,
  formatDisplayValue,
  normalizeRange,
  resolveEffectiveDecimals,
  resolveEffectiveFormat,
  shiftFormulaReferences,
  validateCellAgainstSchema,
} from '../engine/formula';
import { buildDisplayRows, GROUP_HEADER_HEIGHT } from '../engine/grouping';
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from '../engine/seed';
import {
  analyzeFormulaCursor,
  computeSuggestedRanges,
  extractFormulaReferences,
  formatPickedRangeRef,
  getColumnDataRange,
  getRowDataRange,
  resolveFormulaPickSpan,
  type FormulaFunctionMeta,
  type SuggestedFormulaRange,
} from '../engine/formulaCatalog';
import type { RemoteCellFlash } from '../hooks/useCollaborativeWorkbook';
import { ColumnTypeIcon, ColumnTypeMenu, getColumnTypeLabel } from './ColumnTypeMenu';
import { FormulaHelperPopover } from './FormulaHelperPopover';

const ROW_HEADER_WIDTH = 48;
const COL_HEADER_HEIGHT = 28;

interface SpreadsheetGridProps {
  workbook: WorkbookData;
  sheet: SheetData;
  selection: SelectionRange;
  collaborators: Collaborator[];
  selfClientId: string;
  editingCell: CellCoord | null;
  editDraft: string;
  onChangeSelection: (sel: SelectionRange) => void;
  onStartEdit: (coord: CellCoord, initialValue?: string) => void;
  onChangeEditDraft: (val: string) => void;
  onCommitEdit: (moveDir?: 'down' | 'right' | 'none') => void;
  onCancelEdit: () => void;
  onApplyPatches: (patches: CellPatch[]) => void;
  onResizeSheet: (colWidths?: Record<number, number>, rowHeights?: Record<number, number>) => void;
  onSetColumnType: (col: number, schema: ColumnSchema) => void;
  collapsedGroups: Set<string>;
  onToggleGroupCollapse: (groupKey: string) => void;
  onGroupByColumn: (col: number) => void;
  onAddRowInGroup: (groupPathValues: { col: number; raw: string }[]) => void;
  onInsertRow: (atRow: number) => void;
  onDeleteRow: (atRow: number) => void;
  onInsertCol: (atCol: number) => void;
  onDeleteCol: (atCol: number) => void;
  onApplyStyle: (patch: Partial<CellStyle>) => void;
  onUndo: () => void;
  onRedo: () => void;
  onOpenFindReplace: () => void;
  recentlyUpdatedCells: Record<string, RemoteCellFlash>;
  commentCountsByCell: Record<string, { open: number; total: number }>;
  commentsByCell?: Record<string, CellComment[]>;
  onOpenCellComment: (coord: CellCoord) => void;
  onOpenRowHeight?: (rows: number[]) => void;
  onBlockedEdit?: (locker: Collaborator, coord: CellCoord) => void;
  readOnly?: boolean;
  canCopy?: boolean;
  onReadOnlyAction?: (reason?: string) => void;
  sortState?: { col: number; direction: 'asc' | 'desc' } | null;
  onSortColumn?: (direction: 'asc' | 'desc', col?: number) => void;
  onUploadImageToCell?: (coord: CellCoord, file: File) => void;
  scrollTarget: CellCoord | null;
  onClearScrollTarget: () => void;
}

interface ContextMenuState {
  x: number;
  y: number;
  row: number;
  col: number;
  isColHeader?: boolean;
  isRowHeader?: boolean;
}

interface TypeMenuState {
  col: number;
  x: number;
  y: number;
}

export const SpreadsheetGrid: React.FC<SpreadsheetGridProps> = ({
  workbook,
  sheet,
  selection,
  collaborators,
  selfClientId,
  editingCell,
  editDraft,
  onChangeSelection,
  onStartEdit,
  onChangeEditDraft,
  onCommitEdit,
  onCancelEdit,
  onApplyPatches,
  onResizeSheet,
  onSetColumnType,
  collapsedGroups,
  onToggleGroupCollapse,
  onGroupByColumn,
  onAddRowInGroup,
  onInsertRow,
  onDeleteRow,
  onInsertCol,
  onDeleteCol,
  onApplyStyle,
  onUndo,
  onRedo,
  onOpenFindReplace,
  recentlyUpdatedCells,
  commentCountsByCell,
  commentsByCell = {},
  onOpenCellComment,
  onOpenRowHeight,
  onBlockedEdit,
  readOnly = false,
  canCopy = true,
  onReadOnlyAction,
  sortState = null,
  onSortColumn,
  onUploadImageToCell,
  scrollTarget,
  onClearScrollTarget,
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const cellInputRef = useRef<HTMLTextAreaElement>(null);
  const dateInputRef = useRef<HTMLInputElement>(null);
  const cellImageInputRef = useRef<HTMLInputElement>(null);

  const isComposingRef = useRef(false);
  const editViaPointerRef = useRef(false);
  const refocusProxyAfterEditRef = useRef(false);
  const prevEditingCellRef = useRef<CellCoord | null>(null);
  const editDraftRef = useRef(editDraft);
  editDraftRef.current = editDraft;
  const lastGridDraftRef = useRef(editDraft);

  const activePickSpanRef = useRef<{ start: number; end: number } | null>(null);
  const lastPickAnchorRef = useRef<CellCoord | null>(null);
  const formulaPickDragRef = useRef<{
    anchorCell: CellCoord;
    startIdx: number;
    endIdx: number;
    targetInput: HTMLTextAreaElement | HTMLInputElement | null;
  } | null>(null);

  const [localDraft, setLocalDraft] = useState('');
  const [datePickerEditMode, setDatePickerEditMode] = useState(false);
  const [formulaCursorPos, setFormulaCursorPos] = useState<number>(0);
  const [fnAutoIndex, setFnAutoIndex] = useState<number>(0);
  const [formulaPickPreview, setFormulaPickPreview] = useState<SelectionRange | null>(null);
  const [editorRenderHeight, setEditorRenderHeight] = useState<number>(DEFAULT_ROW_HEIGHT);
  const [isSelecting, setIsSelecting] = useState(false);
  const [fillTarget, setFillTarget] = useState<SelectionRange | null>(null);
  const [localColWidths, setLocalColWidths] = useState<Record<number, number>>({});
  const [localRowHeights, setLocalRowHeights] = useState<Record<number, number>>({});
  const [resizeTooltip, setResizeTooltip] = useState<{
    label: string;
    x: number;
    y: number;
  } | null>(null);
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
  const [typeMenu, setTypeMenu] = useState<TypeMenuState | null>(null);
  const [editingHeaderCol, setEditingHeaderCol] = useState<number | null>(null);
  const [headerTitleDraft, setHeaderTitleDraft] = useState('');
  const [pendingImageTarget, setPendingImageTarget] = useState<CellCoord | null>(null);
  const [dragOverCell, setDragOverCell] = useState<string | null>(null);
  const [imageLightbox, setImageLightbox] = useState<{
    coord: CellCoord;
    image: CellImage;
  } | null>(null);
  const [hoveredCommentCell, setHoveredCommentCell] = useState<{
    key: string;
    row: number;
    col: number;
    rect: { left: number; right: number; top: number; bottom: number };
  } | null>(null);

  const getActiveFormulaInput = useCallback((): HTMLTextAreaElement | HTMLInputElement | null => {
    const active = document.activeElement;
    if (active instanceof HTMLInputElement && active.dataset.formulaInput === 'true') {
      return active;
    }
    return cellInputRef.current;
  }, []);

  const applyFormulaRangeInsertion = useCallback(
    (refText: string, anchor: CellCoord) => {
      const targetInput = getActiveFormulaInput();
      const curDraft = editDraftRef.current;
      const curPos = targetInput?.selectionStart ?? formulaCursorPos;
      const pickSpan = resolveFormulaPickSpan(
        curDraft,
        curPos,
        activePickSpanRef.current
      );
      if (!pickSpan) return false;

      const nextDraft =
        curDraft.slice(0, pickSpan.start) +
        refText +
        curDraft.slice(pickSpan.end);
      const nextEnd = pickSpan.start + refText.length;
      activePickSpanRef.current = { start: pickSpan.start, end: nextEnd };
      lastPickAnchorRef.current = anchor;
      setFormulaPickPreview(null);
      setFormulaCursorPos(nextEnd);
      lastGridDraftRef.current = nextDraft;
      onChangeEditDraft(nextDraft);

      requestAnimationFrame(() => {
        if (targetInput) {
          targetInput.focus({ preventScroll: true });
          try {
            targetInput.setSelectionRange(nextEnd, nextEnd);
          } catch {
            // ignore
          }
        }
      });
      return true;
    },
    [formulaCursorPos, getActiveFormulaInput, onChangeEditDraft]
  );

  const focusGridInput = useCallback(() => {
    if (editingHeaderCol !== null || typeMenu !== null) return;
    cellInputRef.current?.focus({ preventScroll: true });
  }, [editingHeaderCol, typeMenu]);

  const shouldUseDatePickerOnOpen = useCallback(
    (coord: CellCoord): boolean => {
      const colSchema = sheet.colTypes?.[coord.col];
      const raw = sheet.cells[cellKey(coord.row, coord.col)]?.raw ?? '';
      return (
        colSchema?.type === 'date' &&
        !raw.startsWith('=') &&
        (raw === '' || /^\d{4}-\d{2}-\d{2}$/.test(raw))
      );
    },
    [sheet.cells, sheet.colTypes]
  );

  const openImagePickerForCell = useCallback(
    (coord: CellCoord) => {
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      setPendingImageTarget(coord);
      requestAnimationFrame(() => {
        cellImageInputRef.current?.click();
      });
    },
    [onReadOnlyAction, readOnly]
  );

  const dragStateRef = useRef<{
    type: 'select' | 'fill' | 'col-resize' | 'row-resize' | 'row-select';
    startX: number;
    startY: number;
    index: number;
    initialSize: number;
    currentSize?: number;
    anchorRow?: number;
    targetRows?: number[];
    currentFillTarget?: SelectionRange | null;
  } | null>(null);

  // Sync local resize previews when remote sheet changes
  useEffect(() => {
    setLocalColWidths({});
  }, [sheet.colWidths]);

  useEffect(() => {
    setLocalRowHeights({});
  }, [sheet.rowHeights]);

  // Manage input focus and caret placement when entering/leaving edit mode
  useLayoutEffect(() => {
    const prev = prevEditingCellRef.current;
    prevEditingCellRef.current = editingCell;

    if (!editingCell) {
      isComposingRef.current = false;
      setLocalDraft('');
      setDatePickerEditMode(false);
      editViaPointerRef.current = false;
      activePickSpanRef.current = null;
      lastPickAnchorRef.current = null;
      formulaPickDragRef.current = null;
      setFormulaPickPreview(null);
      setFormulaCursorPos(0);
      setFnAutoIndex(0);
      if (refocusProxyAfterEditRef.current) {
        refocusProxyAfterEditRef.current = false;
        focusGridInput();
      }
      return;
    }

    setLocalDraft('');

    const activeEl = document.activeElement as HTMLElement | null;
    const isFormulaBarFocused =
      activeEl instanceof HTMLInputElement && activeEl.dataset.formulaInput === 'true';

    const enteredEditMode =
      !prev || prev.row !== editingCell.row || prev.col !== editingCell.col;
    const externalDraftChanged = editDraft !== lastGridDraftRef.current;
    lastGridDraftRef.current = editDraft;

    if (isFormulaBarFocused) {
      setFormulaCursorPos(activeEl.selectionStart ?? editDraft.length);
      editViaPointerRef.current = false;
      return;
    }

    if (!enteredEditMode && !externalDraftChanged) return;

    if (datePickerEditMode && dateInputRef.current) {
      dateInputRef.current.focus({ preventScroll: true });
      editViaPointerRef.current = false;
      return;
    }

    const inputEl = cellInputRef.current;
    if (!inputEl) return;

    const wasFocused = document.activeElement === inputEl;
    if (!wasFocused) {
      inputEl.focus({ preventScroll: true });
    }

    if ((editViaPointerRef.current || !wasFocused || externalDraftChanged) && !isComposingRef.current) {
      const len = editDraft.length;
      try {
        inputEl.setSelectionRange(len, len);
      } catch {
        // Ignore on non-selectable input types
      }
      setFormulaCursorPos(len);
    } else {
      setFormulaCursorPos(inputEl.selectionStart ?? inputEl.value.length);
    }
    editViaPointerRef.current = false;
  }, [datePickerEditMode, editDraft, editingCell, focusGridInput]);

  // Keep inline textarea height matched to wrapped lines without expanding width beyond column
  useLayoutEffect(() => {
    const el = cellInputRef.current;
    if (!el) return;
    if (!editingCell || datePickerEditMode) {
      el.style.overflowY = 'hidden';
      return;
    }
    const baseH =
      localRowHeights[editingCell.row] ??
      sheet.rowHeights[editingCell.row] ??
      DEFAULT_ROW_HEIGHT;
    el.style.height = `${baseH}px`;
    const needed = Math.min(220, Math.max(baseH, el.scrollHeight + 4));
    el.style.height = `${needed}px`;
    el.style.overflowY = el.scrollHeight + 4 > 220 ? 'auto' : 'hidden';
    setEditorRenderHeight(needed);
  }, [datePickerEditMode, editDraft, editingCell, localColWidths, localRowHeights, sheet.colWidths, sheet.rowHeights]);

  const getColWidth = useCallback(
    (c: number) => localColWidths[c] ?? sheet.colWidths[c] ?? DEFAULT_COL_WIDTH,
    [localColWidths, sheet.colWidths]
  );

  const colOffsets = useMemo(() => {
    const offsets: number[] = [0];
    for (let c = 0; c < sheet.colCount; c++) {
      offsets.push(offsets[c] + getColWidth(c));
    }
    return offsets;
  }, [sheet.colCount, getColWidth]);

  const evalCtx = useMemo(() => createEvalContext(workbook), [workbook]);

  const autoRowHeights = useMemo(() => {
    const heights: Record<number, number> = {};
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (!cell || cell.image) continue;
      const [rStr, cStr] = k.split(',');
      const r = Number(rStr);
      const c = Number(cStr);
      if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
      const style = cell.style;
      if (style?.wrapText === false) continue;
      const colSchema = sheet.colTypes?.[c];
      if (
        colSchema?.type === 'boolean' ||
        colSchema?.type === 'progress' ||
        colSchema?.type === 'image'
      ) {
        continue;
      }
      const effectiveFormat = resolveEffectiveFormat(style?.numberFormat, colSchema);
      const effectiveDecimals = resolveEffectiveDecimals(style, colSchema, effectiveFormat);
      const val = evaluateCell(evalCtx, sheet.id, r, c);
      const display = formatDisplayValue(val, effectiveFormat, effectiveDecimals);
      if (!display) continue;

      const colW = getColWidth(c);
      const extraReserved =
        colSchema?.type === 'person' ||
        colSchema?.type === 'url' ||
        colSchema?.type === 'email' ||
        colSchema?.type === 'phone' ||
        colSchema?.type === 'location' ||
        colSchema?.type === 'barcode'
          ? 20
          : 0;
      const innerWidth = Math.max(24, colW - 14 - extraReserved);
      const fs = style?.fontSize || 13;
      const lineH = Math.round(fs * 1.4);

      const paragraphs = display.split('\n');
      let totalLines = 0;
      for (const para of paragraphs) {
        if (para.length === 0) {
          totalLines += 1;
          continue;
        }
        let px = 0;
        for (let i = 0; i < para.length; i++) {
          const code = para.charCodeAt(i);
          if (code > 255) px += fs;
          else if (code >= 65 && code <= 90) px += fs * 0.72;
          else if (
            code === 32 ||
            code === 105 ||
            code === 108 ||
            code === 46 ||
            code === 44
          ) {
            px += fs * 0.45;
          } else {
            px += fs * 0.62;
          }
        }
        totalLines += Math.max(1, Math.ceil(px / innerWidth));
      }
      if (totalLines > 1) {
        const needed = Math.min(240, totalLines * lineH + 10);
        heights[r] = Math.max(heights[r] ?? DEFAULT_ROW_HEIGHT, needed);
      }
    }
    return heights;
  }, [evalCtx, getColWidth, sheet.cells, sheet.colTypes, sheet.id]);

  const getRowHeight = useCallback(
    (r: number) => {
      if (localRowHeights[r] !== undefined) return localRowHeights[r];
      const explicit = sheet.rowHeights[r];
      if (explicit !== undefined) {
        return Math.max(explicit, autoRowHeights[r] ?? 0);
      }
      return autoRowHeights[r] ?? DEFAULT_ROW_HEIGHT;
    },
    [autoRowHeights, localRowHeights, sheet.rowHeights]
  );

  const isGrouped = Boolean(sheet.groupBy && sheet.groupBy.length > 0);

  const extraRows = useMemo(
    () => (editingCell ? [editingCell.row] : undefined),
    [editingCell]
  );

  const { displayRows } = useMemo(
    () => buildDisplayRows(sheet, evalCtx, sheet.groupBy, collapsedGroups, extraRows),
    [sheet, evalCtx, collapsedGroups, extraRows]
  );

  const { displayRowOffsets, rowToVisIdx, visibleDataRowIndices } = useMemo(() => {
    const offsets: number[] = [0];
    const rToV = new Map<number, number>();
    const visibleData: number[] = [];

    for (let i = 0; i < displayRows.length; i++) {
      const dRow = displayRows[i];
      if (dRow.kind === 'group-header') {
        offsets.push(offsets[i] + GROUP_HEADER_HEIGHT);
      } else {
        rToV.set(dRow.rowIndex, i);
        visibleData.push(dRow.rowIndex);
        offsets.push(offsets[i] + getRowHeight(dRow.rowIndex));
      }
    }
    return {
      displayRowOffsets: offsets,
      rowToVisIdx: rToV,
      visibleDataRowIndices: visibleData,
    };
  }, [displayRows, getRowHeight]);

  const ensureCellVisible = useCallback(
    (row: number, col: number) => {
      const container = containerRef.current;
      if (!container) return;
      const targetLeft = colOffsets[col] ?? 0;
      const visIdx = rowToVisIdx.get(row);
      if (visIdx === undefined) return;
      const targetTop = displayRowOffsets[visIdx] ?? 0;
      const w = getColWidth(col);
      const h = getRowHeight(row);

      const viewLeft = container.scrollLeft;
      const viewTop = container.scrollTop;
      const viewW = container.clientWidth - ROW_HEADER_WIDTH;
      const viewH = container.clientHeight - COL_HEADER_HEIGHT;

      if (targetLeft < viewLeft) {
        container.scrollLeft = Math.max(0, targetLeft - 24);
      } else if (targetLeft + w > viewLeft + viewW) {
        container.scrollLeft = targetLeft + w - viewW + 24;
      }

      if (targetTop < viewTop) {
        container.scrollTop = Math.max(0, targetTop - 24);
      } else if (targetTop + h > viewTop + viewH) {
        container.scrollTop = targetTop + h - viewH + 24;
      }
    },
    [colOffsets, displayRowOffsets, getColWidth, getRowHeight, rowToVisIdx]
  );

  // Scroll to requested cell (e.g. jump to collaborator or Name Box navigation)
  useEffect(() => {
    if (!scrollTarget || !containerRef.current) return;
    ensureCellVisible(scrollTarget.row, scrollTarget.col);
    focusGridInput();
    onClearScrollTarget();
  }, [scrollTarget, ensureCellVisible, focusGridInput, onClearScrollTarget]);

  const normSel = useMemo(() => normalizeRange(selection), [selection]);

  // Copy & Paste helpers
  const copySelectionToClipboard = useCallback(async () => {
    if (!canCopy) {
      onReadOnlyAction?.('当前工作表禁止只读成员复制或导出数据');
      return;
    }
    const lines: string[] = [];
    for (let r = normSel.minRow; r <= normSel.maxRow; r++) {
      const cols: string[] = [];
      for (let c = normSel.minCol; c <= normSel.maxCol; c++) {
        const cell = sheet.cells[cellKey(r, c)];
        if (!cell) {
          cols.push('');
        } else {
          const val = evaluateCell(evalCtx, sheet.id, r, c);
          cols.push(val === null || val === undefined ? '' : String(val));
        }
      }
      lines.push(cols.join('\t'));
    }
    const tsv = lines.join('\n');
    try {
      await navigator.clipboard.writeText(tsv);
    } catch {
      // Clipboard fallback ignored if blocked
    }
  }, [canCopy, evalCtx, normSel, onReadOnlyAction, sheet.cells, sheet.id]);

  const remoteCollaborators = useMemo(
    () =>
      collaborators.filter(
        (c) => c.clientId !== selfClientId && c.sheetId === sheet.id
      ),
    [collaborators, selfClientId, sheet.id]
  );

  const lockedCellMap = useMemo(() => {
    const m = new Map<string, Collaborator>();
    for (const c of remoteCollaborators) {
      if (c.editingCell) {
        m.set(cellKey(c.editingCell.row, c.editingCell.col), c);
      }
    }
    return m;
  }, [remoteCollaborators]);

  const selectionAnchorLocker = lockedCellMap.get(
    cellKey(selection.start.row, selection.start.col)
  );

  const clearSelectionCells = useCallback(() => {
    if (readOnly) {
      onReadOnlyAction?.();
      return;
    }
    const patches: CellPatch[] = [];
    for (let r = normSel.minRow; r <= normSel.maxRow; r++) {
      for (let c = normSel.minCol; c <= normSel.maxCol; c++) {
        const k = cellKey(r, c);
        const locker = lockedCellMap.get(k);
        if (locker) {
          onBlockedEdit?.(locker, { row: r, col: c });
          continue;
        }
        if (sheet.cells[k]) {
          patches.push({ key: k, cell: null });
        }
      }
    }
    if (patches.length > 0) {
      onApplyPatches(patches);
    }
  }, [lockedCellMap, normSel, onApplyPatches, onBlockedEdit, onReadOnlyAction, readOnly, sheet.cells]);

  const pasteFromText = useCallback(
    (text: string) => {
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      if (!text) return;
      const rows = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
      if (rows.length > 1 && rows[rows.length - 1] === '') {
        rows.pop();
      }
      const patches: CellPatch[] = [];
      const startRow = selection.start.row;
      const startCol = selection.start.col;

      for (let dr = 0; dr < rows.length; dr++) {
        const r = startRow + dr;
        if (r >= sheet.rowCount) break;
        const cols = rows[dr].split('\t');
        for (let dc = 0; dc < cols.length; dc++) {
          const c = startCol + dc;
          if (c >= sheet.colCount) break;
          const val = cols[dc];
          const k = cellKey(r, c);
          const locker = lockedCellMap.get(k);
          if (locker) {
            onBlockedEdit?.(locker, { row: r, col: c });
            continue;
          }
          const existing = sheet.cells[k];
          if (val === '' && !existing?.style) {
            if (existing) patches.push({ key: k, cell: null });
          } else {
            patches.push({
              key: k,
              cell: { ...existing, raw: val },
            });
          }
        }
      }
      if (patches.length > 0) {
        onApplyPatches(patches);
        onChangeSelection({
          start: { row: startRow, col: startCol },
          end: {
            row: Math.min(sheet.rowCount - 1, startRow + rows.length - 1),
            col: Math.min(
              sheet.colCount - 1,
              startCol + Math.max(0, (rows[0]?.split('\t').length || 1) - 1)
            ),
          },
        });
      }
    },
    [lockedCellMap, onApplyPatches, onBlockedEdit, onChangeSelection, onReadOnlyAction, readOnly, selection.start, sheet.cells, sheet.colCount, sheet.rowCount]
  );

  const handlePasteAction = useCallback(async () => {
    try {
      const text = await navigator.clipboard.readText();
      pasteFromText(text);
    } catch {
      // Rely on native onPaste event
    }
  }, [pasteFromText]);

  // Autofill computation when releasing fill handle
  const commitFillDrag = useCallback(
    (target: SelectionRange) => {
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      const src = normSel;
      const dst = normalizeRange(target);
      const patches: CellPatch[] = [];

      // Fill downwards / upwards
      if (dst.maxRow > src.maxRow || dst.minRow < src.minRow) {
        const srcHeight = src.maxRow - src.minRow + 1;
        for (let r = dst.minRow; r <= dst.maxRow; r++) {
          if (r >= src.minRow && r <= src.maxRow) continue;
          for (let c = src.minCol; c <= src.maxCol; c++) {
            const offset = ((r - src.minRow) % srcHeight + srcHeight) % srcHeight;
            const srcRow = src.minRow + offset;
            const srcCell = sheet.cells[cellKey(srcRow, c)];
            const targetKey = cellKey(r, c);
            if (!srcCell) {
              if (sheet.cells[targetKey]) patches.push({ key: targetKey, cell: null });
              continue;
            }
            const rowDelta = r - srcRow;
            let newRaw = srcCell.raw;
            if (srcCell.raw.startsWith('=')) {
              newRaw = shiftFormulaReferences(srcCell.raw, rowDelta, 0);
            } else if (/^-?\d+(\.\d+)?$/.test(srcCell.raw.trim()) && srcHeight === 1) {
              // Increment pure numeric single-row value by 1 per row if step > 0, or check 2-cell trend
              const baseNum = Number(srcCell.raw.trim());
              newRaw = String(baseNum + rowDelta);
            } else if (
              srcHeight >= 2 &&
              /^-?\d+(\.\d+)?$/.test(srcCell.raw.trim()) &&
              /^-?\d+(\.\d+)?$/.test((sheet.cells[cellKey(src.minRow + 1, c)]?.raw || '').trim())
            ) {
              const v0 = Number(sheet.cells[cellKey(src.minRow, c)].raw.trim());
              const v1 = Number(sheet.cells[cellKey(src.minRow + 1, c)].raw.trim());
              const step = v1 - v0;
              newRaw = String(v0 + step * (r - src.minRow));
            }
            patches.push({
              key: targetKey,
              cell: { ...srcCell, raw: newRaw },
            });
          }
        }
      } else if (dst.maxCol > src.maxCol || dst.minCol < src.minCol) {
        const srcWidth = src.maxCol - src.minCol + 1;
        for (let c = dst.minCol; c <= dst.maxCol; c++) {
          if (c >= src.minCol && c <= src.maxCol) continue;
          for (let r = src.minRow; r <= src.maxRow; r++) {
            const offset = ((c - src.minCol) % srcWidth + srcWidth) % srcWidth;
            const srcCol = src.minCol + offset;
            const srcCell = sheet.cells[cellKey(r, srcCol)];
            const targetKey = cellKey(r, c);
            if (!srcCell) {
              if (sheet.cells[targetKey]) patches.push({ key: targetKey, cell: null });
              continue;
            }
            const colDelta = c - srcCol;
            const newRaw = srcCell.raw.startsWith('=')
              ? shiftFormulaReferences(srcCell.raw, 0, colDelta)
              : srcCell.raw;
            patches.push({
              key: targetKey,
              cell: { ...srcCell, raw: newRaw },
            });
          }
        }
      }

      if (patches.length > 0) {
        onApplyPatches(patches);
      }
      onChangeSelection(target);
    },
    [normSel, onApplyPatches, onChangeSelection, sheet.cells]
  );

  // Global mouse move / up listeners for drag selection, fill handle, and col/row resize
  useEffect(() => {
    function handleMouseMove(e: MouseEvent) {
      const drag = dragStateRef.current;
      if (!drag) return;

      if (drag.type === 'col-resize') {
        const delta = e.clientX - drag.startX;
        const nextW = Math.max(54, Math.min(480, drag.initialSize + delta));
        drag.currentSize = nextW;
        setLocalColWidths((prev) => ({ ...prev, [drag.index]: nextW }));
      } else if (drag.type === 'row-resize') {
        const delta = e.clientY - drag.startY;
        const nextH = Math.max(22, Math.min(360, drag.initialSize + delta));
        drag.currentSize = nextH;
        const rowsToResize =
          drag.targetRows && drag.targetRows.length > 0 ? drag.targetRows : [drag.index];
        setLocalRowHeights((prev) => {
          const next = { ...prev };
          for (const rIdx of rowsToResize) {
            next[rIdx] = nextH;
          }
          return next;
        });
        setResizeTooltip({
          label:
            rowsToResize.length > 1
              ? `行高: ${nextH} px (已选 ${rowsToResize.length} 行)`
              : `行高: ${nextH} px`,
          x: e.clientX + 12,
          y: e.clientY - 12,
        });
      }
    }

    function handleMouseUp() {
      setResizeTooltip(null);
      if (formulaPickDragRef.current) {
        const { endIdx, targetInput } = formulaPickDragRef.current;
        formulaPickDragRef.current = null;
        setFormulaPickPreview(null);
        setFormulaCursorPos(endIdx);
        requestAnimationFrame(() => {
          if (targetInput) {
            targetInput.focus({ preventScroll: true });
            try {
              targetInput.setSelectionRange(endIdx, endIdx);
            } catch {
              // ignore
            }
          }
        });
      }

      const drag = dragStateRef.current;
      if (!drag) return;
      dragStateRef.current = null;

      if (drag.type === 'col-resize') {
        if (drag.currentSize !== undefined) {
          onResizeSheet({ [drag.index]: drag.currentSize }, undefined);
        }
      } else if (drag.type === 'row-resize') {
        if (drag.currentSize !== undefined) {
          const rowsToResize =
            drag.targetRows && drag.targetRows.length > 0 ? drag.targetRows : [drag.index];
          const patch: Record<number, number> = {};
          for (const rIdx of rowsToResize) {
            patch[rIdx] = drag.currentSize;
          }
          onResizeSheet(undefined, patch);
        }
      } else if (drag.type === 'select' || drag.type === 'row-select') {
        setIsSelecting(false);
      } else if (drag.type === 'fill') {
        const target = drag.currentFillTarget;
        setFillTarget(null);
        if (target) {
          commitFillDrag(target);
        }
      }
    }

    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, [commitFillDrag, onResizeSheet]);

  useEffect(() => {
    function closeCtx() {
      setContextMenu(null);
    }
    window.addEventListener('click', closeCtx);
    return () => window.removeEventListener('click', closeCtx);
  }, []);

  const handleCellMouseEnter = (row: number, col: number) => {
    if (formulaPickDragRef.current) {
      const drag = formulaPickDragRef.current;
      const curDraft = editDraftRef.current;
      const refText = formatPickedRangeRef(drag.anchorCell, { row, col });
      const nextDraft =
        curDraft.slice(0, drag.startIdx) + refText + curDraft.slice(drag.endIdx);
      const nextEnd = drag.startIdx + refText.length;
      drag.endIdx = nextEnd;
      activePickSpanRef.current = { start: drag.startIdx, end: nextEnd };
      setFormulaPickPreview({ start: drag.anchorCell, end: { row, col } });
      setFormulaCursorPos(nextEnd);
      lastGridDraftRef.current = nextDraft;
      onChangeEditDraft(nextDraft);
      requestAnimationFrame(() => {
        if (drag.targetInput) {
          try {
            drag.targetInput.setSelectionRange(nextEnd, nextEnd);
          } catch {
            // ignore
          }
        }
      });
      return;
    }

    if (isSelecting && dragStateRef.current?.type === 'select') {
      onChangeSelection({ start: selection.start, end: { row, col } });
    } else if (dragStateRef.current?.type === 'fill') {
      const src = normSel;
      const dRow = Math.max(0, row - src.maxRow, src.minRow - row);
      const dCol = Math.max(0, col - src.maxCol, src.minCol - col);
      const nextFill: SelectionRange =
        dRow >= dCol
          ? {
              start: { row: Math.min(src.minRow, row), col: src.minCol },
              end: { row: Math.max(src.maxRow, row), col: src.maxCol },
            }
          : {
              start: { row: src.minRow, col: Math.min(src.minCol, col) },
              end: { row: src.maxRow, col: Math.max(src.maxCol, col) },
            };
      dragStateRef.current.currentFillTarget = nextFill;
      setFillTarget(nextFill);
    }
  };

  const handleSelectionKeyDown = (
    e: React.KeyboardEvent<HTMLElement>,
    fromProxyInput: boolean
  ) => {
    const target = e.target as HTMLElement | null;
    if (!fromProxyInput) {
      if (
        editingCell ||
        editingHeaderCol !== null ||
        typeMenu !== null ||
        (target &&
          (target.tagName === 'INPUT' ||
            target.tagName === 'TEXTAREA' ||
            target.tagName === 'SELECT' ||
            target.isContentEditable))
      ) {
        return;
      }
    } else {
      if (editingHeaderCol !== null || typeMenu !== null) {
        return;
      }
      if (
        e.nativeEvent.isComposing ||
        isComposingRef.current ||
        e.key === 'Process' ||
        e.keyCode === 229
      ) {
        if (readOnly) {
          e.preventDefault();
          onReadOnlyAction?.();
        } else if (selectionAnchorLocker) {
          e.preventDefault();
          onBlockedEdit?.(selectionAnchorLocker, selection.start);
        }
        e.stopPropagation();
        return;
      }
    }

    const isMod = e.ctrlKey || e.metaKey;

    if (isMod && e.key.toLowerCase() === 'c') {
      e.preventDefault();
      copySelectionToClipboard();
      return;
    }
    if (isMod && e.key.toLowerCase() === 'x') {
      e.preventDefault();
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      copySelectionToClipboard();
      clearSelectionCells();
      return;
    }
    if (isMod && e.key.toLowerCase() === 'z') {
      e.preventDefault();
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      if (e.shiftKey) onRedo();
      else onUndo();
      return;
    }
    if (isMod && e.key.toLowerCase() === 'y') {
      e.preventDefault();
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      onRedo();
      return;
    }
    if (isMod && e.key.toLowerCase() === 'f') {
      e.preventDefault();
      onOpenFindReplace();
      return;
    }
    if (isMod && e.key.toLowerCase() === 'a') {
      e.preventDefault();
      onChangeSelection({
        start: { row: 0, col: 0 },
        end: { row: sheet.rowCount - 1, col: sheet.colCount - 1 },
      });
      return;
    }
    if (isMod && e.key.toLowerCase() === 'b') {
      e.preventDefault();
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      const cur = sheet.cells[cellKey(selection.start.row, selection.start.col)]?.style;
      onApplyStyle({ bold: !cur?.bold });
      return;
    }
    if (isMod && e.key.toLowerCase() === 'i') {
      e.preventDefault();
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      const cur = sheet.cells[cellKey(selection.start.row, selection.start.col)]?.style;
      onApplyStyle({ italic: !cur?.italic });
      return;
    }
    if (isMod && e.key.toLowerCase() === 'u') {
      e.preventDefault();
      if (readOnly) {
        onReadOnlyAction?.();
        return;
      }
      const cur = sheet.cells[cellKey(selection.start.row, selection.start.col)]?.style;
      onApplyStyle({ underline: !cur?.underline });
      return;
    }

    const stepRow = (currentRow: number, dr: number): number => {
      if (!isGrouped) {
        return Math.max(0, Math.min(sheet.rowCount - 1, currentRow + dr));
      }
      const pos = visibleDataRowIndices.indexOf(currentRow);
      if (pos === -1) return visibleDataRowIndices[0] ?? 0;
      const nextPos = Math.max(0, Math.min(visibleDataRowIndices.length - 1, pos + dr));
      return visibleDataRowIndices[nextPos] ?? currentRow;
    };

    const moveFocus = (dr: number, dc: number, extend = false) => {
      if (extend) {
        const nextRow = dr !== 0 ? stepRow(selection.end.row, dr) : selection.end.row;
        const nextCol = Math.max(0, Math.min(sheet.colCount - 1, selection.end.col + dc));
        onChangeSelection({ start: selection.start, end: { row: nextRow, col: nextCol } });
        ensureCellVisible(nextRow, nextCol);
      } else {
        const nextRow = dr !== 0 ? stepRow(selection.start.row, dr) : selection.start.row;
        const nextCol = Math.max(0, Math.min(sheet.colCount - 1, selection.start.col + dc));
        onChangeSelection({
          start: { row: nextRow, col: nextCol },
          end: { row: nextRow, col: nextCol },
        });
        ensureCellVisible(nextRow, nextCol);
      }
    };

    switch (e.key) {
      case 'ArrowUp':
        e.preventDefault();
        moveFocus(-1, 0, e.shiftKey);
        return;
      case 'ArrowDown':
        e.preventDefault();
        moveFocus(1, 0, e.shiftKey);
        return;
      case 'ArrowLeft':
        e.preventDefault();
        moveFocus(0, -1, e.shiftKey);
        return;
      case 'ArrowRight':
        e.preventDefault();
        moveFocus(0, 1, e.shiftKey);
        return;
      case 'Tab':
        e.preventDefault();
        moveFocus(0, e.shiftKey ? -1 : 1, false);
        return;
      case 'Enter':
        e.preventDefault();
        moveFocus(e.shiftKey ? -1 : 1, 0, false);
        return;
      case 'F2':
        e.preventDefault();
        if (readOnly) {
          onReadOnlyAction?.();
          return;
        }
        editViaPointerRef.current = true;
        setDatePickerEditMode(shouldUseDatePickerOnOpen(selection.start));
        onStartEdit(selection.start);
        return;
      case 'Delete':
      case 'Backspace':
        e.preventDefault();
        clearSelectionCells();
        return;
    }

    // Direct typing enters edit mode immediately
    if (!isMod && !e.altKey && e.key.length === 1) {
      if (readOnly) {
        e.preventDefault();
        onReadOnlyAction?.();
        return;
      }
      if (selectionAnchorLocker) {
        e.preventDefault();
        onBlockedEdit?.(selectionAnchorLocker, selection.start);
        return;
      }
      if (fromProxyInput) {
        // Let the proxy <input> natively receive the character (and any subsequent rapid keys)
        // so onChange triggers edit mode without dropping fast keystrokes.
        return;
      }
      e.preventDefault();
      editViaPointerRef.current = false;
      setDatePickerEditMode(false);
      focusGridInput();
      onStartEdit(selection.start, e.key);
    }
  };

  const handleGridKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    handleSelectionKeyDown(e, false);
  };

  const totalWidth = colOffsets[sheet.colCount];
  const totalHeight = displayRowOffsets[displayRows.length] ?? 0;

  const selStartVis = rowToVisIdx.get(selection.start.row);
  const selEndVis = rowToVisIdx.get(selection.end.row);
  const selMinVis =
    selStartVis !== undefined && selEndVis !== undefined
      ? Math.min(selStartVis, selEndVis)
      : selStartVis;
  const selMaxVis =
    selStartVis !== undefined && selEndVis !== undefined
      ? Math.max(selStartVis, selEndVis)
      : selStartVis;

  const selVisible = selMinVis !== undefined && selMaxVis !== undefined;
  const selLeft = ROW_HEADER_WIDTH + colOffsets[normSel.minCol];
  const selTop = selVisible ? COL_HEADER_HEIGHT + (displayRowOffsets[selMinVis!] ?? 0) : -9999;
  const selWidth = colOffsets[normSel.maxCol + 1] - colOffsets[normSel.minCol];
  const selHeight = selVisible
    ? (displayRowOffsets[selMaxVis! + 1] ?? 0) - (displayRowOffsets[selMinVis!] ?? 0)
    : 0;

  const fillNorm = fillTarget ? normalizeRange(fillTarget) : null;
  const fillMinVis = fillNorm ? rowToVisIdx.get(fillNorm.minRow) : undefined;
  const fillMaxVis = fillNorm ? rowToVisIdx.get(fillNorm.maxRow) : undefined;

  return (
    <div
      ref={containerRef}
      tabIndex={0}
      onFocus={(e) => {
        if (e.target === containerRef.current) {
          focusGridInput();
        }
      }}
      onMouseLeave={() => {
        if (hoveredCommentCell) setHoveredCommentCell(null);
      }}
      onScroll={() => {
        if (hoveredCommentCell) setHoveredCommentCell(null);
      }}
      onMouseDown={(e) => {
        if (hoveredCommentCell) setHoveredCommentCell(null);
        if (e.target === containerRef.current && e.button === 0) {
          e.preventDefault();
          if (editingCell) onCommitEdit('none');
          focusGridInput();
        }
      }}
      onKeyDown={handleGridKeyDown}
      onPaste={(e) => {
        if (editingCell || editingHeaderCol !== null || typeMenu !== null) return;
        const files = Array.from(e.clipboardData.files || []);
        const imageFile = files.find((f) => f.type.startsWith('image/'));
        if (imageFile && onUploadImageToCell) {
          e.preventDefault();
          if (readOnly) {
            onReadOnlyAction?.();
            return;
          }
          onUploadImageToCell(selection.start, imageFile);
          return;
        }
        const text = e.clipboardData.getData('text/plain');
        if (text) {
          e.preventDefault();
          pasteFromText(text);
        }
      }}
      className="flex-1 overflow-auto relative bg-white outline-none sheet-scroll select-none"
    >
      <div
        className="relative"
        style={{
          width: ROW_HEADER_WIDTH + totalWidth,
          height: COL_HEADER_HEIGHT + totalHeight,
        }}
      >
        {/* Top-Left Select All Corner */}
        <div
          onMouseDown={(e) => {
            if (e.button === 0) e.preventDefault();
          }}
          onClick={() => {
            if (editingCell) onCommitEdit('none');
            onChangeSelection({
              start: { row: 0, col: 0 },
              end: { row: sheet.rowCount - 1, col: sheet.colCount - 1 },
            });
            focusGridInput();
          }}
          style={{ width: ROW_HEADER_WIDTH, height: COL_HEADER_HEIGHT }}
          className="sticky top-0 left-0 z-30 bg-[#F4F6F8] border-r border-b border-slate-300/90 flex items-end justify-end p-1 cursor-pointer hover:bg-slate-200/70"
          data-tip="全选工作表"
        >
          <span className="w-0 h-0 border-l-[9px] border-l-transparent border-b-[9px] border-b-slate-400/75" />
        </div>

        {/* Sticky Column Headers */}
        <div
          className="sticky top-0 z-20 flex bg-[#F4F6F8]"
          style={{
            marginLeft: ROW_HEADER_WIDTH,
            marginTop: -COL_HEADER_HEIGHT,
            height: COL_HEADER_HEIGHT,
            width: totalWidth,
          }}
        >
          {Array.from({ length: sheet.colCount }).map((_, c) => {
            const w = getColWidth(c);
            const isColSelected = c >= normSel.minCol && c <= normSel.maxCol;
            const colSchema = sheet.colTypes?.[c];
            const hasTypedSchema = colSchema && colSchema.type !== 'general';
            const customTitle = colSchema?.title?.trim() || '';
            const headerLabel = customTitle || colIndexToLetter(c);
            const isEditingThisHeader = editingHeaderCol === c;

            const commitHeaderRename = () => {
              const clean = headerTitleDraft.trim() || undefined;
              const prevClean = colSchema?.title?.trim() || undefined;
              if (clean !== prevClean) {
                onSetColumnType(c, {
                  ...(colSchema || { type: 'general' }),
                  type: colSchema?.type || 'general',
                  title: clean,
                });
              }
              setEditingHeaderCol(null);
            };

            return (
              <div
                key={c}
                style={{ width: w, height: COL_HEADER_HEIGHT }}
                onMouseDown={(e) => {
                  if (isEditingThisHeader || e.button !== 0) return;
                  e.preventDefault();
                }}
                onClick={(e) => {
                  if (isEditingThisHeader) return;
                  if (editingCell && editDraft.startsWith('=')) {
                    const targetInput = getActiveFormulaInput();
                    const curPos = targetInput?.selectionStart ?? formulaCursorPos;
                    const pickSpan = resolveFormulaPickSpan(
                      editDraft,
                      curPos,
                      activePickSpanRef.current
                    );
                    if (pickSpan) {
                      const colPicked = getColumnDataRange(sheet, evalCtx, c, editingCell);
                      if (
                        e.shiftKey &&
                        lastPickAnchorRef.current &&
                        pickSpan.action === 'replace'
                      ) {
                        const anchorColPicked = getColumnDataRange(
                          sheet,
                          evalCtx,
                          lastPickAnchorRef.current.col,
                          editingCell
                        );
                        const rStart = Math.min(
                          colPicked.range.start.row,
                          anchorColPicked.range.start.row
                        );
                        const rEnd = Math.max(
                          colPicked.range.end.row,
                          anchorColPicked.range.end.row
                        );
                        const combinedRef = formatPickedRangeRef(
                          { row: rStart, col: lastPickAnchorRef.current.col },
                          { row: rEnd, col: c }
                        );
                        applyFormulaRangeInsertion(combinedRef, lastPickAnchorRef.current);
                      } else {
                        applyFormulaRangeInsertion(colPicked.refText, colPicked.range.start);
                      }
                      return;
                    }
                  }
                  if (editingCell) onCommitEdit('none');
                  if (e.shiftKey) {
                    onChangeSelection({
                      start: { row: 0, col: selection.start.col },
                      end: { row: sheet.rowCount - 1, col: c },
                    });
                  } else {
                    onChangeSelection({
                      start: { row: 0, col: c },
                      end: { row: sheet.rowCount - 1, col: c },
                    });
                  }
                  focusGridInput();
                }}
                onDoubleClick={(e) => {
                  if (readOnly) return;
                  e.stopPropagation();
                  setHeaderTitleDraft(customTitle);
                  setEditingHeaderCol(c);
                }}
                onContextMenu={(e) => {
                  e.preventDefault();
                  setContextMenu({ x: e.clientX, y: e.clientY, row: 0, col: c, isColHeader: true });
                }}
                data-tip={
                  customTitle
                    ? `${customTitle}（第 ${colIndexToLetter(c)} 列${hasTypedSchema ? ` · ${getColumnTypeLabel(colSchema.type)}` : ''} · 双击重命名）`
                    : hasTypedSchema
                    ? `第 ${colIndexToLetter(c)} 列 · 数据类型：${getColumnTypeLabel(colSchema.type)}（双击命名，点击右侧排序或修改类型）`
                    : `第 ${colIndexToLetter(c)} 列（双击命名，点击右侧排序或设定数据类型）`
                }
                className={`group relative shrink-0 border-r border-slate-300/90 px-1.5 flex items-center justify-between gap-1 text-xs font-medium cursor-pointer transition-colors ${
                  isColSelected
                    ? 'bg-[#D4EAE1] text-[#006045] font-semibold border-b-2 border-b-[#007A55]'
                    : 'bg-[#F4F6F8] text-slate-700 border-b border-slate-300/90 hover:bg-slate-200/70'
                }`}
              >
                {hasTypedSchema && !isEditingThisHeader && (
                  <span className="shrink-0 flex items-center justify-center">
                    <ColumnTypeIcon
                      type={colSchema.type}
                      className="w-3.5 h-3.5 text-emerald-700"
                    />
                  </span>
                )}
                {isEditingThisHeader ? (
                  <input
                    type="text"
                    autoFocus
                    value={headerTitleDraft}
                    onChange={(e) => setHeaderTitleDraft(e.target.value)}
                    onBlur={commitHeaderRename}
                    onMouseDown={(e) => e.stopPropagation()}
                    onClick={(e) => e.stopPropagation()}
                    onKeyDown={(e) => {
                      e.stopPropagation();
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        commitHeaderRename();
                      } else if (e.key === 'Escape') {
                        e.preventDefault();
                        setEditingHeaderCol(null);
                      }
                    }}
                    placeholder={colIndexToLetter(c)}
                    className="w-full h-5 px-1 text-xs font-semibold text-slate-900 bg-white border border-emerald-600 rounded outline-none select-text"
                  />
                ) : (
                  <span
                    className={`flex-1 min-w-0 truncate ${
                      customTitle ? 'font-semibold text-slate-900' : 'font-mono-tabular font-semibold text-center text-slate-500'
                    }`}
                  >
                    {headerLabel}
                  </span>
                )}
                {!readOnly && !isEditingThisHeader && (
                  <div className="flex items-center justify-end gap-0.5 shrink-0">
                    {onSortColumn && (
                      <button
                        type="button"
                        onMouseDown={(e) => e.stopPropagation()}
                        onClick={(e) => {
                          e.stopPropagation();
                          const nextDir =
                            sortState?.col === c && sortState.direction === 'asc'
                              ? 'desc'
                              : 'asc';
                          onSortColumn(nextDir, c);
                        }}
                        data-tip={
                          sortState?.col === c
                            ? sortState.direction === 'asc'
                              ? `「${headerLabel}」当前升序 · 点击切换降序`
                              : `「${headerLabel}」当前降序 · 点击切换升序`
                            : `按「${headerLabel}」升序排列`
                        }
                        className={`w-4 h-4 rounded flex items-center justify-center transition-opacity shrink-0 cursor-pointer hover:bg-slate-300/70 ${
                          sortState?.col === c
                            ? 'opacity-100 text-emerald-700 bg-emerald-100/80'
                            : 'opacity-45 group-hover:opacity-100 text-slate-500'
                        }`}
                      >
                        {sortState?.col === c ? (
                          sortState.direction === 'asc' ? (
                            <ArrowUp className="w-3 h-3" />
                          ) : (
                            <ArrowDown className="w-3 h-3" />
                          )
                        ) : (
                          <ArrowUpDown className="w-3 h-3" />
                        )}
                      </button>
                    )}
                    <button
                      type="button"
                      onMouseDown={(e) => e.stopPropagation()}
                      onClick={(e) => {
                        e.stopPropagation();
                        const rect = (e.currentTarget as HTMLButtonElement).getBoundingClientRect();
                        setTypeMenu({ col: c, x: rect.left - 180, y: rect.bottom + 2 });
                      }}
                      data-tip={`「${headerLabel}」表头配置（名称 / 排序 / 数据类型）`}
                      className={`w-4 h-4 rounded flex items-center justify-center transition-opacity shrink-0 cursor-pointer hover:bg-slate-300/70 ${
                        hasTypedSchema || typeMenu?.col === c
                          ? 'opacity-90 text-slate-600'
                          : 'opacity-45 group-hover:opacity-100 text-slate-500'
                      }`}
                    >
                      <ChevronDown className="w-3 h-3" />
                    </button>
                  </div>
                )}
                {!readOnly && (
                  <div
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      dragStateRef.current = {
                        type: 'col-resize',
                        startX: e.clientX,
                        startY: e.clientY,
                        index: c,
                        initialSize: w,
                      };
                    }}
                    className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-emerald-600/50"
                  />
                )}
              </div>
            );
          })}
        </div>

        {/* Grid Rows + Sticky Row Headers + Group Headers */}
        <div>
          {displayRows.map((dRow, visIdx) => {
            if (dRow.kind === 'group-header') {
              const groupColType = sheet.colTypes?.[dRow.col]?.type;
              return (
                <div
                  key={dRow.groupKey}
                  style={{ height: GROUP_HEADER_HEIGHT }}
                  className={`flex border-b ${
                    dRow.level === 0
                      ? 'bg-slate-100/95 border-slate-300'
                      : 'bg-slate-50/95 border-slate-200'
                  }`}
                >
                  {/* Sticky Left Row Gutter with Expand/Collapse Toggle */}
                  <div
                    style={{ width: ROW_HEADER_WIDTH, height: GROUP_HEADER_HEIGHT }}
                    onClick={() => onToggleGroupCollapse(dRow.groupKey)}
                    data-tip={dRow.collapsed ? '展开分组' : '折叠分组'}
                    className="sticky left-0 z-15 shrink-0 border-r border-slate-300 bg-inherit flex items-center justify-center text-slate-500 hover:text-slate-900 cursor-pointer"
                  >
                    {dRow.collapsed ? (
                      <ChevronRight className="w-3.5 h-3.5" />
                    ) : (
                      <ChevronDown className="w-3.5 h-3.5" />
                    )}
                  </div>

                  {/* Group Row Cells (Sticky Title Overlay + Column-Aligned Summaries) */}
                  <div className="relative flex items-center" style={{ width: totalWidth }}>
                    <div
                      style={{ left: ROW_HEADER_WIDTH }}
                      className="sticky z-10 w-0 overflow-visible h-full flex items-center shrink-0"
                    >
                      <div
                        onClick={() => onToggleGroupCollapse(dRow.groupKey)}
                        style={{ paddingLeft: `${10 + dRow.level * 18}px` }}
                        className={`group/gh h-full flex items-center gap-2 pr-4 cursor-pointer whitespace-nowrap ${
                          dRow.level === 0 ? 'bg-slate-100' : 'bg-slate-50'
                        }`}
                      >
                        <span className="text-[11px] text-slate-500">
                          {dRow.colTitle}:
                        </span>
                        {groupColType === 'person' && dRow.rawGroupValue !== '' ? (
                          <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-900">
                            <span
                              style={{ backgroundColor: getPersonColor(dRow.valueLabel) }}
                              className="w-4 h-4 rounded-full text-white text-[10px] font-semibold flex items-center justify-center shrink-0"
                            >
                              {dRow.valueLabel.slice(0, 1)}
                            </span>
                            <span>{dRow.valueLabel}</span>
                          </span>
                        ) : (
                          <span
                            className={`text-xs font-semibold ${
                              dRow.rawGroupValue === '' ? 'text-slate-400 italic' : 'text-slate-900'
                            }`}
                          >
                            {dRow.valueLabel}
                          </span>
                        )}
                        <span className="text-xs text-slate-500 tabular-nums">
                          · {dRow.count} 条
                        </span>
                        {!readOnly && (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              onAddRowInGroup(dRow.groupPathValues);
                            }}
                            data-tip="在此分组中新增一行记录"
                            className="opacity-0 group-hover/gh:opacity-100 h-5 px-1.5 ml-1 text-[11px] font-medium text-emerald-700 hover:bg-emerald-100/80 rounded flex items-center gap-0.5 transition-opacity cursor-pointer"
                          >
                            <Plus className="w-3 h-3" />
                            <span>新增</span>
                          </button>
                        )}
                      </div>
                    </div>

                    {/* Column-Aligned Numeric Summaries */}
                    {Array.from({ length: sheet.colCount }).map((__, c) => {
                      const w = getColWidth(c);
                      const summaryText = dRow.summaries[c];
                      return (
                        <div
                          key={c}
                          style={{ width: w, height: GROUP_HEADER_HEIGHT }}
                          className="shrink-0 px-1.5 border-r border-slate-200/70 flex items-center justify-end overflow-hidden"
                        >
                          {summaryText && c >= 1 && (
                            <span className="text-[11px] font-mono-tabular text-slate-500 truncate">
                              {summaryText}
                            </span>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              );
            }

            const r = dRow.rowIndex;
            const h = getRowHeight(r);
            const isRowSelected = r >= normSel.minRow && r <= normSel.maxRow;

            return (
              <div
                key={r}
                style={{ height: h }}
                className="flex"
              >
                {/* Sticky Row Header */}
                <div
                  style={{ width: ROW_HEADER_WIDTH, height: h }}
                  onMouseDown={(e) => {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    if (e.shiftKey || (editingCell && editDraft.startsWith('='))) return;
                    if (editingCell) onCommitEdit('none');
                    dragStateRef.current = {
                      type: 'row-select',
                      startX: e.clientX,
                      startY: e.clientY,
                      index: r,
                      initialSize: 0,
                      anchorRow: r,
                    };
                    onChangeSelection({
                      start: { row: r, col: 0 },
                      end: { row: r, col: sheet.colCount - 1 },
                    });
                    focusGridInput();
                  }}
                  onMouseEnter={() => {
                    const drag = dragStateRef.current;
                    if (drag?.type === 'row-select' && drag.anchorRow !== undefined) {
                      onChangeSelection({
                        start: { row: drag.anchorRow, col: 0 },
                        end: { row: r, col: sheet.colCount - 1 },
                      });
                    }
                  }}
                  onClick={(e) => {
                    if (editingCell && editDraft.startsWith('=')) {
                      const targetInput = getActiveFormulaInput();
                      const curPos = targetInput?.selectionStart ?? formulaCursorPos;
                      const pickSpan = resolveFormulaPickSpan(
                        editDraft,
                        curPos,
                        activePickSpanRef.current
                      );
                      if (pickSpan) {
                        const rowPicked = getRowDataRange(sheet, r, editingCell);
                        if (
                          e.shiftKey &&
                          lastPickAnchorRef.current &&
                          pickSpan.action === 'replace'
                        ) {
                          const anchorRowPicked = getRowDataRange(
                            sheet,
                            lastPickAnchorRef.current.row,
                            editingCell
                          );
                          const cStart = Math.min(
                            rowPicked.range.start.col,
                            anchorRowPicked.range.start.col
                          );
                          const cEnd = Math.max(
                            rowPicked.range.end.col,
                            anchorRowPicked.range.end.col
                          );
                          const combinedRef = formatPickedRangeRef(
                            { row: lastPickAnchorRef.current.row, col: cStart },
                            { row: r, col: cEnd }
                          );
                          applyFormulaRangeInsertion(combinedRef, lastPickAnchorRef.current);
                        } else {
                          applyFormulaRangeInsertion(rowPicked.refText, rowPicked.range.start);
                        }
                        return;
                      }
                    }
                    if (editingCell) onCommitEdit('none');
                    if (e.shiftKey) {
                      onChangeSelection({
                        start: { row: selection.start.row, col: 0 },
                        end: { row: r, col: sheet.colCount - 1 },
                      });
                    }
                    focusGridInput();
                  }}
                  onContextMenu={(e) => {
                    e.preventDefault();
                    const fullRowSelected =
                      normSel.minCol === 0 && normSel.maxCol === sheet.colCount - 1;
                    const insideSelectedRows =
                      fullRowSelected && r >= normSel.minRow && r <= normSel.maxRow;
                    if (!insideSelectedRows) {
                      onChangeSelection({
                        start: { row: r, col: 0 },
                        end: { row: r, col: sheet.colCount - 1 },
                      });
                    }
                    setContextMenu({
                      x: e.clientX,
                      y: e.clientY,
                      row: r,
                      col: 0,
                      isRowHeader: true,
                    });
                  }}
                  className={`sticky left-0 z-10 shrink-0 border-b border-slate-300/90 flex items-center justify-center text-xs font-mono-tabular transition-colors cursor-pointer ${
                    isRowSelected
                      ? 'bg-[#D4EAE1] text-[#006045] font-semibold border-r-2 border-r-[#007A55]'
                      : 'bg-[#F4F6F8] text-slate-600 border-r border-slate-300/90 hover:bg-slate-200/70'
                  }`}
                >
                  <span>{r + 1}</span>
                  {!readOnly && (
                    <div
                      onMouseDown={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        const fullRowSelected =
                          normSel.minCol === 0 && normSel.maxCol === sheet.colCount - 1;
                        const targetRows: number[] = [];
                        if (
                          fullRowSelected &&
                          r >= normSel.minRow &&
                          r <= normSel.maxRow
                        ) {
                          for (let rr = normSel.minRow; rr <= normSel.maxRow; rr++) {
                            targetRows.push(rr);
                          }
                        } else {
                          targetRows.push(r);
                        }
                        dragStateRef.current = {
                          type: 'row-resize',
                          startX: e.clientX,
                          startY: e.clientY,
                          index: r,
                          initialSize: h,
                          targetRows,
                        };
                      }}
                      onDoubleClick={(e) => {
                        e.stopPropagation();
                        const fullRowSelected =
                          normSel.minCol === 0 && normSel.maxCol === sheet.colCount - 1;
                        const targetRows: number[] = [];
                        if (
                          fullRowSelected &&
                          r >= normSel.minRow &&
                          r <= normSel.maxRow
                        ) {
                          for (let rr = normSel.minRow; rr <= normSel.maxRow; rr++) {
                            targetRows.push(rr);
                          }
                        } else {
                          targetRows.push(r);
                        }
                        const patch: Record<number, number> = {};
                        for (const rr of targetRows) {
                          patch[rr] = autoRowHeights[rr] ?? DEFAULT_ROW_HEIGHT;
                        }
                        onResizeSheet(undefined, patch);
                      }}
                      data-tip="拖动修改行高（选中多行可同步批量调整；双击适应内容高度）"
                      className="absolute bottom-0 left-0 right-0 h-1.5 cursor-row-resize hover:bg-emerald-600/50"
                    />
                  )}
                </div>

                {/* Cells in Row */}
                {Array.from({ length: sheet.colCount }).map((__, c) => {
                  const w = getColWidth(c);
                  const k = cellKey(r, c);
                  const cell: CellData | undefined = sheet.cells[k];
                  const style = cell?.style;
                  const colSchema = sheet.colTypes?.[c];
                  const isDataRow = true;
                  const effectiveFormat = resolveEffectiveFormat(style?.numberFormat, colSchema);
                  const effectiveDecimals = resolveEffectiveDecimals(style, colSchema, effectiveFormat);
                  const val = cell ? evaluateCell(evalCtx, sheet.id, r, c) : null;
                  const display = cell
                    ? formatDisplayValue(val, effectiveFormat, effectiveDecimals)
                    : '';
                  const validation =
                    isDataRow && cell
                      ? validateCellAgainstSchema(val, cell.raw, colSchema)
                      : { valid: true };

                  const isCheckboxCell =
                    isDataRow &&
                    colSchema?.type === 'boolean' &&
                    !(cell?.raw?.startsWith('='));

                  const isError = typeof val === 'string' && val.startsWith('#');
                  const isNumeric = typeof val === 'number';
                  const align =
                    style?.align ||
                    (isCheckboxCell
                      ? 'center'
                      : isNumeric
                      ? 'right'
                      : colSchema?.type === 'date'
                      ? 'center'
                      : 'left');

                  const remoteFlash = recentlyUpdatedCells[`${sheet.id}|${k}`];
                  const commentStat = commentCountsByCell[k];
                  const locker = lockedCellMap.get(k);
                  const titleParts: string[] = [];
                  if (!validation.valid && validation.message) titleParts.push(validation.message);
                  if (locker) titleParts.push(`${locker.name} 正在编辑（防覆盖锁定）`);
                  if (remoteFlash) titleParts.push(`刚刚由 ${remoteFlash.by} 更新`);

                  return (
                    <div
                      key={c}
                      data-tip={titleParts.length > 0 ? titleParts.join(' · ') : undefined}
                      onMouseDown={(e) => {
                        if (hoveredCommentCell) setHoveredCommentCell(null);
                        if (e.button !== 0) return;
                        e.preventDefault();

                        // If currently editing a formula, allow clicking/dragging cells to insert or update range reference
                        if (editingCell && editDraft.startsWith('=')) {
                          const targetInput = getActiveFormulaInput();
                          const curPos = targetInput?.selectionStart ?? editDraft.length;
                          const pickSpan = resolveFormulaPickSpan(
                            editDraft,
                            curPos,
                            activePickSpanRef.current
                          );
                          if (pickSpan) {
                            const anchor =
                              e.shiftKey &&
                              lastPickAnchorRef.current &&
                              pickSpan.action === 'replace'
                                ? lastPickAnchorRef.current
                                : { row: r, col: c };
                            const refText = formatPickedRangeRef(anchor, { row: r, col: c });
                            const nextDraft =
                              editDraft.slice(0, pickSpan.start) +
                              refText +
                              editDraft.slice(pickSpan.end);
                            const nextEnd = pickSpan.start + refText.length;

                            activePickSpanRef.current = { start: pickSpan.start, end: nextEnd };
                            lastPickAnchorRef.current = anchor;
                            formulaPickDragRef.current = {
                              anchorCell: anchor,
                              startIdx: pickSpan.start,
                              endIdx: nextEnd,
                              targetInput,
                            };
                            setFormulaPickPreview({ start: anchor, end: { row: r, col: c } });
                            setFormulaCursorPos(nextEnd);
                            lastGridDraftRef.current = nextDraft;
                            onChangeEditDraft(nextDraft);
                            requestAnimationFrame(() => {
                              if (targetInput) {
                                targetInput.focus({ preventScroll: true });
                                try {
                                  targetInput.setSelectionRange(nextEnd, nextEnd);
                                } catch {
                                  // ignore
                                }
                              }
                            });
                            return;
                          }
                        }

                        if (editingCell && (editingCell.row !== r || editingCell.col !== c)) {
                          onCommitEdit('none');
                        }
                        if (e.shiftKey) {
                          onChangeSelection({
                            start: selection.start,
                            end: { row: r, col: c },
                          });
                        } else {
                          dragStateRef.current = {
                            type: 'select',
                            startX: e.clientX,
                            startY: e.clientY,
                            index: 0,
                            initialSize: 0,
                          };
                          setIsSelecting(true);
                          onChangeSelection({
                            start: { row: r, col: c },
                            end: { row: r, col: c },
                          });
                        }
                        focusGridInput();
                      }}
                      onMouseEnter={(e) => {
                        handleCellMouseEnter(r, c);
                        const cellComments = commentsByCell[k];
                        if (
                          cellComments &&
                          cellComments.length > 0 &&
                          !editingCell &&
                          !isSelecting &&
                          !dragStateRef.current &&
                          !formulaPickDragRef.current
                        ) {
                          const rect = e.currentTarget.getBoundingClientRect();
                          setHoveredCommentCell({
                            key: k,
                            row: r,
                            col: c,
                            rect: {
                              left: rect.left,
                              right: rect.right,
                              top: rect.top,
                              bottom: rect.bottom,
                            },
                          });
                        } else if (hoveredCommentCell) {
                          setHoveredCommentCell(null);
                        }
                      }}
                      onDoubleClick={() => {
                        if (cell?.image) {
                          setImageLightbox({ coord: { row: r, col: c }, image: cell.image });
                          return;
                        }
                        if (readOnly) {
                          onReadOnlyAction?.();
                          return;
                        }
                        if (colSchema?.type === 'image') {
                          openImagePickerForCell({ row: r, col: c });
                          return;
                        }
                        editViaPointerRef.current = true;
                        setDatePickerEditMode(shouldUseDatePickerOnOpen({ row: r, col: c }));
                        onStartEdit({ row: r, col: c });
                      }}
                      onDragOver={(e) => {
                        if (readOnly || !onUploadImageToCell) return;
                        if (Array.from(e.dataTransfer.types || []).includes('Files')) {
                          e.preventDefault();
                          e.dataTransfer.dropEffect = 'copy';
                          if (dragOverCell !== k) setDragOverCell(k);
                        }
                      }}
                      onDragLeave={() => {
                        if (dragOverCell === k) setDragOverCell(null);
                      }}
                      onDrop={(e) => {
                        if (dragOverCell === k) setDragOverCell(null);
                        const files = Array.from(e.dataTransfer.files || []);
                        const imageFile = files.find((f) => f.type.startsWith('image/'));
                        if (!imageFile || !onUploadImageToCell) return;
                        e.preventDefault();
                        e.stopPropagation();
                        if (readOnly) {
                          onReadOnlyAction?.();
                          return;
                        }
                        onChangeSelection({
                          start: { row: r, col: c },
                          end: { row: r, col: c },
                        });
                        onUploadImageToCell({ row: r, col: c }, imageFile);
                      }}
                      onContextMenu={(e) => {
                        e.preventDefault();
                        if (
                          r < normSel.minRow ||
                          r > normSel.maxRow ||
                          c < normSel.minCol ||
                          c > normSel.maxCol
                        ) {
                          onChangeSelection({
                            start: { row: r, col: c },
                            end: { row: r, col: c },
                          });
                        }
                        setContextMenu({ x: e.clientX, y: e.clientY, row: r, col: c });
                      }}
                      style={{
                        width: w,
                        height: h,
                        backgroundColor:
                          dragOverCell === k
                            ? '#ecfdf5'
                            : style?.bgColor || (remoteFlash ? `${remoteFlash.color}18` : undefined),
                        boxShadow:
                          dragOverCell === k
                            ? 'inset 0 0 0 2px #059669'
                            : remoteFlash
                            ? `inset 0 0 0 1px ${remoteFlash.color}88`
                            : undefined,
                        color: isError ? '#dc2626' : style?.color || '#0f172a',
                        fontWeight: style?.bold ? 600 : 400,
                        fontStyle: style?.italic ? 'italic' : 'normal',
                        textDecoration: [
                          style?.underline ? 'underline' : '',
                          style?.strikethrough ? 'line-through' : '',
                        ]
                          .filter(Boolean)
                          .join(' '),
                        fontSize: style?.fontSize ? `${style.fontSize}px` : '13px',
                        justifyContent:
                          align === 'center'
                            ? 'center'
                            : align === 'right'
                            ? 'flex-end'
                            : 'flex-start',
                      }}
                      className={`group/cell relative shrink-0 px-1.5 border-r border-b flex items-center overflow-hidden transition-colors ${
                        style?.borderAll ? 'border-slate-300' : 'border-slate-200/90'
                      } ${isNumeric ? 'font-mono-tabular' : ''}`}
                    >
                      {!validation.valid && (
                        <span
                          className="absolute top-0 right-0 w-0 h-0 border-t-[7px] border-l-[7px] border-t-amber-500 border-l-transparent pointer-events-none"
                          aria-hidden="true"
                        />
                      )}
                      {commentStat && commentStat.total > 0 && (
                        <button
                          type="button"
                          onMouseDown={(e) => e.stopPropagation()}
                          onClick={(e) => {
                            e.stopPropagation();
                            onChangeSelection({ start: { row: r, col: c }, end: { row: r, col: c } });
                            onOpenCellComment({ row: r, col: c });
                          }}
                          data-tip={`查看单元格批注 (${commentStat.total})`}
                          className={`absolute bottom-0 right-0 w-0 h-0 border-b-[8px] border-l-[8px] border-l-transparent cursor-pointer ${
                            commentStat.open > 0 ? 'border-b-blue-600' : 'border-b-slate-300'
                          }`}
                        />
                      )}
                      {locker && locker.editingValue !== undefined && locker.editingValue !== '' ? (
                        <span
                          className="w-full truncate italic opacity-75"
                          style={{ color: locker.color }}
                        >
                          {locker.editingValue}
                        </span>
                      ) : isCheckboxCell ? (
                        <input
                          type="checkbox"
                          disabled={readOnly}
                          checked={
                            val === true ||
                            String(cell?.raw || '').trim().toUpperCase() === 'TRUE'
                          }
                          onMouseDown={(e) => e.stopPropagation()}
                          onChange={(e) => {
                            if (readOnly) {
                              onReadOnlyAction?.();
                              return;
                            }
                            if (locker) {
                              onBlockedEdit?.(locker, { row: r, col: c });
                              return;
                            }
                            const nextVal = e.target.checked ? 'TRUE' : 'FALSE';
                            onApplyPatches([
                              {
                                key: k,
                                cell: { ...cell, raw: nextVal },
                              },
                            ]);
                          }}
                          className="w-3.5 h-3.5 accent-emerald-700 rounded cursor-pointer disabled:cursor-not-allowed disabled:opacity-65"
                        />
                      ) : isDataRow &&
                        colSchema?.type === 'progress' &&
                        typeof val === 'number' &&
                        Number.isFinite(val) ? (
                        <div className="w-full flex items-center gap-2">
                          <div className="flex-1 h-1.5 bg-slate-200 rounded-full overflow-hidden">
                            <div
                              style={{
                                width: `${Math.max(0, Math.min(100, val > 1 && val <= 100 ? val : val * 100))}%`,
                              }}
                              className={`h-full rounded-full transition-all ${
                                (val > 1 && val <= 100 ? val : val * 100) >= 90
                                  ? 'bg-amber-500'
                                  : 'bg-emerald-600'
                              }`}
                            />
                          </div>
                          <span className="text-xs font-mono-tabular text-slate-700 w-9 text-right shrink-0">
                            {display}
                          </span>
                        </div>
                      ) : isDataRow && colSchema?.type === 'person' && display !== '' ? (
                        <div className="w-full flex items-center gap-1.5 min-w-0">
                          <span
                            style={{ backgroundColor: getPersonColor(display) }}
                            className="w-4 h-4 rounded-full text-white text-[10px] font-semibold flex items-center justify-center shrink-0"
                          >
                            {display.slice(0, 1)}
                          </span>
                          <span className="truncate text-slate-800">{display}</span>
                        </div>
                      ) : isDataRow && colSchema?.type === 'url' && display !== '' ? (
                        <div className="w-full flex items-center gap-1 min-w-0">
                          <a
                            href={display.startsWith('http') ? display : `https://${display}`}
                            target="_blank"
                            rel="noopener noreferrer"
                            onMouseDown={(e) => e.stopPropagation()}
                            onClick={(e) => e.stopPropagation()}
                            className="truncate text-blue-700 hover:underline flex-1 min-w-0"
                          >
                            {display}
                          </a>
                          <ExternalLink className="w-3 h-3 text-slate-400 shrink-0" />
                        </div>
                      ) : isDataRow && colSchema?.type === 'email' && display !== '' ? (
                        <div className="w-full flex items-center gap-1 min-w-0">
                          <Mail className="w-3 h-3 text-slate-400 shrink-0" />
                          <a
                            href={`mailto:${display}`}
                            onMouseDown={(e) => e.stopPropagation()}
                            onClick={(e) => e.stopPropagation()}
                            className="truncate text-blue-700 hover:underline"
                          >
                            {display}
                          </a>
                        </div>
                      ) : isDataRow && colSchema?.type === 'phone' && display !== '' ? (
                        <div className="w-full flex items-center gap-1 min-w-0 font-mono-tabular">
                          <Phone className="w-3 h-3 text-slate-400 shrink-0" />
                          <span className="truncate">{display}</span>
                        </div>
                      ) : isDataRow && colSchema?.type === 'location' && display !== '' ? (
                        <div className="w-full flex items-center gap-1 min-w-0">
                          <MapPin className="w-3 h-3 text-slate-400 shrink-0" />
                          <span className="truncate">{display}</span>
                        </div>
                      ) : cell?.image ? (
                        <div className="w-full h-full py-0.5 flex items-center gap-1.5 min-w-0">
                          <button
                            type="button"
                            onMouseDown={(e) => e.stopPropagation()}
                            onClick={(e) => {
                              e.stopPropagation();
                              setImageLightbox({ coord: { row: r, col: c }, image: cell.image! });
                            }}
                            data-tip={`点击查看大图：${cell.image.name}`}
                            className="h-[calc(100%-2px)] max-w-[52px] min-w-[22px] rounded border border-slate-200 bg-slate-50 overflow-hidden shrink-0 cursor-zoom-in"
                          >
                            <img
                              src={cell.image.url}
                              alt={cell.image.name}
                              className="h-full w-full object-cover"
                            />
                          </button>
                          <span className="text-xs text-slate-700 truncate flex-1 min-w-0">
                            {cell.image.name}
                          </span>
                          {!readOnly && onUploadImageToCell && (
                            <button
                              type="button"
                              onMouseDown={(e) => e.stopPropagation()}
                              onClick={(e) => {
                                e.stopPropagation();
                                openImagePickerForCell({ row: r, col: c });
                              }}
                              data-tip="替换图片"
                              className="opacity-0 group-hover/cell:opacity-100 p-0.5 text-slate-400 hover:text-emerald-700 rounded transition-opacity cursor-pointer shrink-0"
                            >
                              <ImagePlus className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      ) : isDataRow && colSchema?.type === 'image' && display === '' ? (
                        !readOnly && onUploadImageToCell ? (
                          <button
                            type="button"
                            onMouseDown={(e) => e.stopPropagation()}
                            onClick={(e) => {
                              e.stopPropagation();
                              onChangeSelection({
                                start: { row: r, col: c },
                                end: { row: r, col: c },
                              });
                              openImagePickerForCell({ row: r, col: c });
                            }}
                            data-tip="上传图片到当前单元格"
                            className="h-5 px-1.5 text-[11px] font-medium text-emerald-700 bg-emerald-50/70 hover:bg-emerald-100 border border-emerald-200/80 rounded flex items-center gap-1 cursor-pointer transition-colors"
                          >
                            <ImagePlus className="w-3 h-3 shrink-0" />
                            <span>上传图片</span>
                          </button>
                        ) : (
                          <span className="text-slate-300">—</span>
                        )
                      ) : isDataRow && colSchema?.type === 'barcode' && display !== '' ? (
                        <div className="w-full flex items-center gap-1.5 min-w-0 font-mono-tabular">
                          <ScanBarcode className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                          <span className="truncate tracking-tight">{display}</span>
                        </div>
                      ) : (
                        <span
                          className={`w-full ${
                            style?.wrapText === false
                              ? 'whitespace-nowrap truncate'
                              : 'whitespace-pre-wrap break-words leading-[18px] py-[2px]'
                          }`}
                          style={{
                            textAlign: align,
                            overflowWrap: style?.wrapText === false ? undefined : 'anywhere',
                          }}
                        >
                          {display}
                        </span>
                      )}
                    </div>
                  );
                })}
              </div>
            );
          })}
        </div>

        {/* Remote Collaborators Selections & Live Cursors */}
        {remoteCollaborators.map((collab) => {
          if (!collab.selection) return null;
          const rNorm = normalizeRange(collab.selection);
          const vStart = rowToVisIdx.get(collab.selection.start.row);
          const vEnd = rowToVisIdx.get(collab.selection.end.row);
          if (vStart === undefined || vEnd === undefined) return null;
          const vMin = Math.min(vStart, vEnd);
          const vMax = Math.max(vStart, vEnd);
          const left = ROW_HEADER_WIDTH + (colOffsets[rNorm.minCol] ?? 0);
          const top = COL_HEADER_HEIGHT + (displayRowOffsets[vMin] ?? 0);
          const width = (colOffsets[rNorm.maxCol + 1] ?? 0) - (colOffsets[rNorm.minCol] ?? 0);
          const height = (displayRowOffsets[vMax + 1] ?? 0) - (displayRowOffsets[vMin] ?? 0);
          const isEditingHere = collab.editingCell !== null;
          const tagBelow = vMin === 0;

          return (
            <div
              key={collab.clientId}
              style={{
                left,
                top,
                width,
                height,
                borderColor: collab.color,
                backgroundColor: isEditingHere ? `${collab.color}1e` : `${collab.color}12`,
              }}
              className={`absolute pointer-events-none border-2 z-15 transition-all duration-75 ${
                isEditingHere ? 'border-dashed' : ''
              }`}
            >
              <div
                style={{ backgroundColor: collab.color }}
                className={`absolute -left-0.5 px-2 py-0.5 text-[10px] font-medium text-white whitespace-nowrap shadow-sm flex items-center gap-1 rounded-full ${
                  tagBelow ? 'top-full mt-1' : '-top-5'
                }`}
              >
                {isEditingHere && <Lock className="w-2.5 h-2.5 shrink-0" />}
                <span>{collab.name}</span>
                {isEditingHere && <span className="opacity-90">· 编辑中</span>}
              </div>
            </div>
          );
        })}

        {/* Local Active Selection Range + Fill Handle */}
        {selVisible && (
          <div
            style={{
              left: selLeft,
              top: selTop,
              width: selWidth,
              height: selHeight,
            }}
            className="absolute pointer-events-none border-2 border-[#007A55] bg-[#007A55]/[0.07] z-15"
          >
            {/* Active anchor cell clear highlight when multi-selected */}
            {!isGrouped && (normSel.minRow !== normSel.maxRow || normSel.minCol !== normSel.maxCol) && (
              <div
                style={{
                  left: (colOffsets[selection.start.col] ?? 0) - (colOffsets[normSel.minCol] ?? 0),
                  top: (displayRowOffsets[selStartVis!] ?? 0) - (displayRowOffsets[selMinVis!] ?? 0),
                  width: getColWidth(selection.start.col),
                  height: getRowHeight(selection.start.row),
                }}
                className="absolute bg-white/60 ring-1 ring-[#007A55]/60"
              />
            )}

            {/* Fill Handle */}
            {!readOnly && !editingCell && !isGrouped && (
              <div
                onMouseDown={(e) => {
                  e.stopPropagation();
                  e.preventDefault();
                  dragStateRef.current = {
                    type: 'fill',
                    startX: e.clientX,
                    startY: e.clientY,
                    index: 0,
                    initialSize: 0,
                    currentFillTarget: selection,
                  };
                  setFillTarget(selection);
                }}
                data-tip="拖动向下或向右智能填充公式与序列"
                className="pointer-events-auto absolute -right-1.5 -bottom-1.5 w-2.5 h-2.5 bg-[#007A55] border-[1.5px] border-white rounded-[1px] cursor-crosshair"
              />
            )}
          </div>
        )}

        {/* Fill Handle Drag Preview */}
        {fillNorm && fillMinVis !== undefined && fillMaxVis !== undefined && (
          <div
            style={{
              left: ROW_HEADER_WIDTH + colOffsets[fillNorm.minCol],
              top: COL_HEADER_HEIGHT + (displayRowOffsets[fillMinVis] ?? 0),
              width: colOffsets[fillNorm.maxCol + 1] - colOffsets[fillNorm.minCol],
              height: (displayRowOffsets[fillMaxVis + 1] ?? 0) - (displayRowOffsets[fillMinVis] ?? 0),
            }}
            className="absolute pointer-events-none border-2 border-dashed border-emerald-700 bg-emerald-500/5 z-20"
          />
        )}

        {/* Formula Referenced Cells & Active Pick Range Overlays */}
        {editingCell &&
          editDraft.startsWith('=') &&
          extractFormulaReferences(editDraft).map((refItem, idx) => {
            const vMin = rowToVisIdx.get(refItem.minRow);
            const vMax = rowToVisIdx.get(refItem.maxRow);
            if (vMin === undefined || vMax === undefined) return null;
            const topVis = Math.min(vMin, vMax);
            const botVis = Math.max(vMin, vMax);
            const cMin = Math.max(0, Math.min(sheet.colCount - 1, refItem.minCol));
            const cMax = Math.max(0, Math.min(sheet.colCount - 1, refItem.maxCol));
            const rLeft = ROW_HEADER_WIDTH + (colOffsets[cMin] ?? 0);
            const rTop = COL_HEADER_HEIGHT + (displayRowOffsets[topVis] ?? 0);
            const rWidth = (colOffsets[cMax + 1] ?? 0) - (colOffsets[cMin] ?? 0);
            const rHeight = (displayRowOffsets[botVis + 1] ?? 0) - (displayRowOffsets[topVis] ?? 0);
            if (rWidth <= 0 || rHeight <= 0) return null;

            return (
              <div
                key={`${refItem.token}-${idx}`}
                style={{
                  left: rLeft,
                  top: rTop,
                  width: rWidth,
                  height: rHeight,
                  borderColor: refItem.color,
                  backgroundColor: `${refItem.color}14`,
                }}
                className="absolute pointer-events-none border-2 border-dashed z-15"
              />
            );
          })}

        {formulaPickPreview && (() => {
          const pNorm = normalizeRange(formulaPickPreview);
          const vMin = rowToVisIdx.get(pNorm.minRow);
          const vMax = rowToVisIdx.get(pNorm.maxRow);
          if (vMin === undefined || vMax === undefined) return null;
          const topVis = Math.min(vMin, vMax);
          const botVis = Math.max(vMin, vMax);
          return (
            <div
              style={{
                left: ROW_HEADER_WIDTH + (colOffsets[pNorm.minCol] ?? 0),
                top: COL_HEADER_HEIGHT + (displayRowOffsets[topVis] ?? 0),
                width: (colOffsets[pNorm.maxCol + 1] ?? 0) - (colOffsets[pNorm.minCol] ?? 0),
                height: (displayRowOffsets[botVis + 1] ?? 0) - (displayRowOffsets[topVis] ?? 0),
              }}
              className="absolute pointer-events-none border-2 border-emerald-600 bg-emerald-500/10 z-20"
            />
          );
        })()}

        {/* Unified Cell Input (Focus Proxy when selected + Visible Editor when editing) */}
        {(() => {
          const isEditingVisible = Boolean(editingCell && rowToVisIdx.has(editingCell.row));
          const editColSchema = editingCell ? sheet.colTypes?.[editingCell.col] : undefined;
          const useDatePicker =
            isEditingVisible &&
            datePickerEditMode &&
            editColSchema?.type === 'date' &&
            !editDraft.startsWith('=');

          const isSingleOptionPicker =
            isEditingVisible &&
            (editColSchema?.type === 'select' || editColSchema?.type === 'person') &&
            !editDraft.startsWith('=');
          const isMultiOptionPicker =
            isEditingVisible &&
            editColSchema?.type === 'multi_select' &&
            !editDraft.startsWith('=');
          const pickerOptions =
            editColSchema?.type === 'person'
              ? Array.from(
                  new Set([
                    ...(editColSchema.options || []),
                    ...collaborators.map((c) => c.name),
                  ])
                ).filter(Boolean)
              : editColSchema?.options || [];

          const currentMultiSet = new Set(
            editDraft
              .split(/[,，、]+/)
              .map((s) => s.trim())
              .filter(Boolean)
          );

          const editVisIdx = isEditingVisible ? rowToVisIdx.get(editingCell!.row)! : 0;
          const editorLeft = isEditingVisible
            ? ROW_HEADER_WIDTH + (colOffsets[editingCell!.col] ?? 0)
            : selVisible
            ? ROW_HEADER_WIDTH + (colOffsets[selection.start.col] ?? 0) + 2
            : -9999;
          const editorTop = isEditingVisible
            ? COL_HEADER_HEIGHT + (displayRowOffsets[editVisIdx] ?? 0)
            : selVisible
            ? COL_HEADER_HEIGHT + (displayRowOffsets[selStartVis!] ?? 0) + 4
            : -9999;
          const editorWidth = isEditingVisible ? getColWidth(editingCell!.col) : 1;
          const editorHeight = isEditingVisible ? getRowHeight(editingCell!.row) : 1;

          const formulaCtx =
            isEditingVisible && editDraft.startsWith('=')
              ? analyzeFormulaCursor(editDraft, formulaCursorPos)
              : null;
          const canPickFormulaRange =
            isEditingVisible &&
            editDraft.startsWith('=') &&
            Boolean(
              resolveFormulaPickSpan(
                editDraft,
                formulaCursorPos,
                activePickSpanRef.current
              )
            );
          const suggestedRanges: SuggestedFormulaRange[] =
            isEditingVisible &&
            editingCell &&
            formulaCtx?.kind === 'signature' &&
            canPickFormulaRange
              ? computeSuggestedRanges(sheet, evalCtx, editingCell, formulaCtx.fn.name)
              : [];

          const acceptAutocompleteFn = (fn: FormulaFunctionMeta) => {
            if (!formulaCtx || formulaCtx.kind !== 'autocomplete') return;
            const insertText = fn.zeroArgs ? `${fn.name}()` : `${fn.name}(`;
            const nextDraft =
              editDraft.slice(0, formulaCtx.replaceStart) +
              insertText +
              editDraft.slice(formulaCtx.replaceEnd);
            const nextCursor = formulaCtx.replaceStart + insertText.length;
            activePickSpanRef.current = null;
            lastPickAnchorRef.current = null;
            setFnAutoIndex(0);
            setFormulaCursorPos(nextCursor);
            lastGridDraftRef.current = nextDraft;
            onChangeEditDraft(nextDraft);
            requestAnimationFrame(() => {
              const el = cellInputRef.current;
              if (el) {
                el.focus({ preventScroll: true });
                try {
                  el.setSelectionRange(nextCursor, nextCursor);
                } catch {
                  // ignore
                }
              }
            });
          };

          return (
            <>
              {!useDatePicker && (
                <textarea
                  ref={cellInputRef}
                  rows={1}
                  aria-label="单元格输入"
                  readOnly={readOnly || Boolean(editingCell ? lockedCellMap.get(cellKey(editingCell.row, editingCell.col)) : selectionAnchorLocker)}
                  value={editingCell ? editDraft : localDraft}
                  onMouseDown={(e) => {
                    if (isEditingVisible) {
                      e.stopPropagation();
                    }
                  }}
                  onClick={(e) => {
                    if (isEditingVisible) {
                      activePickSpanRef.current = null;
                      setFormulaCursorPos(e.currentTarget.selectionStart ?? editDraft.length);
                    }
                  }}
                  onSelect={(e) => {
                    if (isEditingVisible && editDraft.startsWith('=')) {
                      setFormulaCursorPos(e.currentTarget.selectionStart ?? editDraft.length);
                    }
                  }}
                  onCompositionStart={(e) => {
                    if (readOnly) {
                      onReadOnlyAction?.();
                      e.currentTarget.value = '';
                      setLocalDraft('');
                      return;
                    }
                    if (!editingCell && selectionAnchorLocker) {
                      onBlockedEdit?.(selectionAnchorLocker, selection.start);
                      e.currentTarget.value = '';
                      setLocalDraft('');
                      return;
                    }
                    isComposingRef.current = true;
                    if (!editingCell) {
                      editViaPointerRef.current = false;
                      setDatePickerEditMode(false);
                      const cur = e.currentTarget.value;
                      setLocalDraft(cur);
                      onStartEdit(selection.start, cur);
                    }
                  }}
                  onCompositionEnd={(e) => {
                    isComposingRef.current = false;
                    if (readOnly) {
                      setLocalDraft('');
                      return;
                    }
                    const val = e.currentTarget.value;
                    setLocalDraft(val);
                    setFormulaCursorPos(e.currentTarget.selectionStart ?? val.length);
                    if (!editingCell) {
                      if (selectionAnchorLocker) {
                        onBlockedEdit?.(selectionAnchorLocker, selection.start);
                        setLocalDraft('');
                        return;
                      }
                      lastGridDraftRef.current = val;
                      onStartEdit(selection.start, val);
                    } else {
                      lastGridDraftRef.current = val;
                      onChangeEditDraft(val);
                    }
                  }}
                  onChange={(e) => {
                    if (readOnly) return;
                    const val = e.target.value;
                    const nextCur = e.target.selectionStart ?? val.length;
                    activePickSpanRef.current = null;
                    setFnAutoIndex(0);
                    setFormulaCursorPos(nextCur);
                    if (!editingCell) {
                      if (selectionAnchorLocker) {
                        onBlockedEdit?.(selectionAnchorLocker, selection.start);
                        setLocalDraft('');
                        return;
                      }
                      editViaPointerRef.current = false;
                      setDatePickerEditMode(false);
                      setLocalDraft(val);
                      lastGridDraftRef.current = val;
                      onStartEdit(selection.start, val);
                    } else {
                      lastGridDraftRef.current = val;
                      onChangeEditDraft(val);
                    }
                  }}
                  onKeyDown={(e) => {
                    if (!editingCell) {
                      handleSelectionKeyDown(e, true);
                      return;
                    }
                    e.stopPropagation();
                    if (
                      e.nativeEvent.isComposing ||
                      isComposingRef.current ||
                      e.key === 'Process' ||
                      e.keyCode === 229
                    ) {
                      return;
                    }

                    // Autocomplete keyboard navigation when typing formula function names
                    if (formulaCtx?.kind === 'autocomplete' && formulaCtx.matches.length > 0) {
                      if (e.key === 'ArrowDown') {
                        e.preventDefault();
                        setFnAutoIndex((idx) => (idx + 1) % formulaCtx.matches.length);
                        return;
                      }
                      if (e.key === 'ArrowUp') {
                        e.preventDefault();
                        setFnAutoIndex(
                          (idx) =>
                            (idx - 1 + formulaCtx.matches.length) %
                            formulaCtx.matches.length
                        );
                        return;
                      }
                      if (
                        e.key === 'Tab' ||
                        (e.key === 'Enter' && !e.altKey && formulaCtx.prefix !== '')
                      ) {
                        e.preventDefault();
                        const safeIdx = Math.max(
                          0,
                          Math.min(fnAutoIndex, formulaCtx.matches.length - 1)
                        );
                        acceptAutocompleteFn(formulaCtx.matches[safeIdx]);
                        return;
                      }
                    }

                    if (e.key === 'Enter') {
                      if (e.altKey) {
                        e.preventDefault();
                        const el = e.currentTarget;
                        const s = el.selectionStart ?? editDraft.length;
                        const end = el.selectionEnd ?? editDraft.length;
                        const nextVal = `${editDraft.slice(0, s)}\n${editDraft.slice(end)}`;
                        lastGridDraftRef.current = nextVal;
                        onChangeEditDraft(nextVal);
                        requestAnimationFrame(() => {
                          if (cellInputRef.current) {
                            cellInputRef.current.setSelectionRange(s + 1, s + 1);
                          }
                        });
                        return;
                      }
                      e.preventDefault();
                      const nextRow = e.shiftKey
                        ? editingCell.row
                        : Math.min(sheet.rowCount - 1, editingCell.row + 1);
                      onCommitEdit(e.shiftKey ? 'none' : 'down');
                      ensureCellVisible(nextRow, editingCell.col);
                      focusGridInput();
                    } else if (e.key === 'Tab') {
                      e.preventDefault();
                      if (
                        formulaCtx?.kind === 'signature' &&
                        canPickFormulaRange &&
                        suggestedRanges.length > 0 &&
                        !activePickSpanRef.current
                      ) {
                        const topItem = suggestedRanges[0];
                        applyFormulaRangeInsertion(topItem.refText, topItem.range.start);
                        return;
                      }
                      const nextCol = Math.min(sheet.colCount - 1, editingCell.col + 1);
                      onCommitEdit('right');
                      ensureCellVisible(editingCell.row, nextCol);
                      focusGridInput();
                    } else if (e.key === 'Escape') {
                      e.preventDefault();
                      onCancelEdit();
                      focusGridInput();
                    }
                  }}
                  onKeyUp={(e) => {
                    if (isEditingVisible && editDraft.startsWith('=')) {
                      setFormulaCursorPos(e.currentTarget.selectionStart ?? editDraft.length);
                    }
                  }}
                  onBlur={(e) => {
                    if (!editingCell) {
                      isComposingRef.current = false;
                      setLocalDraft('');
                      return;
                    }
                    if (isComposingRef.current || formulaPickDragRef.current) return;
                    const nextTarget = e.relatedTarget as HTMLElement | null;
                    if (nextTarget?.dataset?.formulaInput === 'true') {
                      return;
                    }
                    onCommitEdit('none');
                  }}
                  style={{
                    left: editorLeft,
                    top: editorTop,
                    ...(isEditingVisible
                      ? {
                          width: editorWidth,
                          minHeight: editorHeight,
                          maxHeight: 220,
                          overflowWrap: 'anywhere',
                        }
                      : { width: 1, height: 1 }),
                  }}
                  className={
                    isEditingVisible
                      ? 'absolute z-30 resize-none overflow-hidden whitespace-pre-wrap break-words px-1.5 py-[4px] text-[13px] leading-[18px] font-mono-tabular bg-white text-slate-900 border-2 border-emerald-700 shadow-md outline-none select-text'
                      : 'absolute z-0 resize-none overflow-hidden p-0 m-0 border-0 opacity-0 pointer-events-none outline-none bg-transparent text-transparent select-text'
                  }
                />
              )}

              {isEditingVisible && formulaCtx && (
                <FormulaHelperPopover
                  context={formulaCtx}
                  activeIndex={fnAutoIndex}
                  left={editorLeft}
                  top={editorTop + Math.max(editorHeight, editorRenderHeight) + 6}
                  canPickRange={canPickFormulaRange}
                  suggestedRanges={suggestedRanges}
                  onSelectFunction={acceptAutocompleteFn}
                  onHoverIndex={setFnAutoIndex}
                  onPickSuggestedRange={(item) => {
                    applyFormulaRangeInsertion(item.refText, item.range.start);
                  }}
                  onPreviewRange={(range) => setFormulaPickPreview(range)}
                />
              )}

              {useDatePicker && (
                <input
                  ref={dateInputRef}
                  type="date"
                  autoFocus
                  value={editDraft}
                  onMouseDown={(e) => e.stopPropagation()}
                  onChange={(e) => onChangeEditDraft(e.target.value)}
                  onKeyDown={(e) => {
                    e.stopPropagation();
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      refocusProxyAfterEditRef.current = true;
                      const nextRow = Math.min(sheet.rowCount - 1, editingCell!.row + 1);
                      onCommitEdit('down');
                      ensureCellVisible(nextRow, editingCell!.col);
                    } else if (e.key === 'Tab') {
                      e.preventDefault();
                      refocusProxyAfterEditRef.current = true;
                      const nextCol = Math.min(sheet.colCount - 1, editingCell!.col + 1);
                      onCommitEdit('right');
                      ensureCellVisible(editingCell!.row, nextCol);
                    } else if (e.key === 'Escape') {
                      e.preventDefault();
                      refocusProxyAfterEditRef.current = true;
                      onCancelEdit();
                    }
                  }}
                  onBlur={(e) => {
                    const nextTarget = e.relatedTarget as HTMLElement | null;
                    if (nextTarget?.dataset?.formulaInput === 'true') return;
                    onCommitEdit('none');
                  }}
                  style={{
                    left: editorLeft,
                    top: editorTop,
                    width: editorWidth,
                    height: editorHeight,
                  }}
                  className="absolute z-30 px-1.5 text-[13px] font-mono-tabular bg-white text-slate-900 border-2 border-emerald-700 shadow-md outline-none select-text"
                />
              )}

              {isEditingVisible && isSingleOptionPicker && pickerOptions.length > 0 && (
                <div
                  style={{
                    left: editorLeft,
                    top: editorTop + editorHeight + 2,
                    minWidth: Math.max(editorWidth, 160),
                  }}
                  className="absolute z-40 bg-white border border-slate-200 rounded-md shadow-lg py-1 max-h-52 overflow-y-auto"
                  onMouseDown={(e) => e.preventDefault()}
                >
                  {pickerOptions.map((opt) => (
                    <button
                      key={opt}
                      type="button"
                      onClick={() => {
                        const k = cellKey(editingCell!.row, editingCell!.col);
                        const existing = sheet.cells[k];
                        onApplyPatches([
                          {
                            key: k,
                            cell: { ...existing, raw: opt },
                          },
                        ]);
                        onCancelEdit();
                        focusGridInput();
                      }}
                      className={`w-full px-2.5 py-1.5 text-left text-xs hover:bg-emerald-50 hover:text-emerald-800 flex items-center justify-between cursor-pointer ${
                        editDraft === opt ? 'bg-emerald-50 text-emerald-800 font-medium' : 'text-slate-700'
                      }`}
                    >
                      <span className="flex items-center gap-2 truncate">
                        {editColSchema?.type === 'person' && (
                          <span
                            style={{ backgroundColor: getPersonColor(opt) }}
                            className="w-4 h-4 rounded-full text-white text-[10px] font-semibold flex items-center justify-center shrink-0"
                          >
                            {opt.slice(0, 1)}
                          </span>
                        )}
                        <span className="truncate">{opt}</span>
                      </span>
                      {editDraft === opt && <Check className="w-3.5 h-3.5 text-emerald-700 shrink-0" />}
                    </button>
                  ))}
                </div>
              )}
              {isEditingVisible && isMultiOptionPicker && pickerOptions.length > 0 && (
                <div
                  style={{
                    left: editorLeft,
                    top: editorTop + editorHeight + 2,
                    minWidth: Math.max(editorWidth, 176),
                  }}
                  className="absolute z-40 bg-white border border-slate-200 rounded-md shadow-lg py-1 max-h-56 overflow-y-auto"
                  onMouseDown={(e) => e.preventDefault()}
                >
                  {pickerOptions.map((opt) => {
                    const checked = currentMultiSet.has(opt);
                    return (
                      <button
                        key={opt}
                        type="button"
                        onClick={() => {
                          const nextSet = new Set(currentMultiSet);
                          if (checked) nextSet.delete(opt);
                          else nextSet.add(opt);
                          const joined = Array.from(nextSet).join(', ');
                          onChangeEditDraft(joined);
                          const k = cellKey(editingCell!.row, editingCell!.col);
                          const existing = sheet.cells[k];
                          onApplyPatches([
                            {
                              key: k,
                              cell: joined === '' && !existing?.style ? null : { ...existing, raw: joined },
                            },
                          ]);
                        }}
                        className={`w-full px-2.5 py-1.5 text-left text-xs hover:bg-emerald-50 flex items-center justify-between cursor-pointer ${
                          checked ? 'text-emerald-800 font-medium bg-emerald-50/60' : 'text-slate-700'
                        }`}
                      >
                        <span className="truncate">{opt}</span>
                        <span
                          className={`w-3.5 h-3.5 rounded border flex items-center justify-center shrink-0 ${
                            checked
                              ? 'bg-emerald-700 border-emerald-700 text-white'
                              : 'border-slate-300 bg-white'
                          }`}
                        >
                          {checked && <Check className="w-2.5 h-2.5" />}
                        </span>
                      </button>
                    );
                  })}
                </div>
              )}
            </>
          );
        })()}
      </div>

      {/* Column Data Type Popover */}
      {typeMenu && (
        <ColumnTypeMenu
          col={typeMenu.col}
          x={typeMenu.x}
          y={typeMenu.y}
          currentSchema={sheet.colTypes?.[typeMenu.col]}
          collaboratorNames={collaborators.map((c) => c.name)}
          canSort={!readOnly}
          currentSortDirection={sortState?.col === typeMenu.col ? sortState.direction : null}
          onSortColumn={(col, dir) => onSortColumn?.(dir, col)}
          onSelectSchema={(col, schema) => onSetColumnType(col, schema)}
          onGenerateAutoNumbers={(col, prefix, digits) => {
            const headerRowEnd = 0;
            let lastNonEmptyRow = headerRowEnd - 1;
            for (const k of Object.keys(sheet.cells)) {
              const [rStr] = k.split(',');
              const r = Number(rStr);
              if (r >= headerRowEnd && sheet.cells[k]?.raw !== '') {
                lastNonEmptyRow = Math.max(lastNonEmptyRow, r);
              }
            }
            const targetEnd = Math.max(lastNonEmptyRow, headerRowEnd + 4);
            const patches: CellPatch[] = [];
            let seq = 1;
            for (let r = headerRowEnd; r <= targetEnd; r++) {
              // Skip rows that have explicit summary formula/label like 合计/汇总
              const firstCellRaw = sheet.cells[cellKey(r, 0)]?.raw || '';
              if (col !== 0 && (firstCellRaw === '合计' || firstCellRaw === '汇总')) {
                continue;
              }
              const k = cellKey(r, col);
              const existing = sheet.cells[k];
              patches.push({
                key: k,
                cell: {
                  ...existing,
                  raw: `${prefix}${String(seq).padStart(digits, '0')}`,
                },
              });
              seq++;
            }
            if (patches.length > 0) {
              onApplyPatches(patches);
            }
          }}
          onClose={() => setTypeMenu(null)}
        />
      )}

      {/* Right-Click Context Menu */}
      {contextMenu && (
        <div
          style={{
            left: Math.max(8, Math.min(contextMenu.x, window.innerWidth - 236)),
            top: Math.max(8, Math.min(contextMenu.y, window.innerHeight - 360)),
          }}
          className="fixed w-56 bg-white border border-slate-200 rounded-lg shadow-xl py-1 z-50 text-xs text-slate-700"
          onClick={(e) => e.stopPropagation()}
        >
          {!readOnly && contextMenu.isColHeader && (() => {
            const colLabel =
              sheet.colTypes?.[contextMenu.col]?.title?.trim() ||
              `第 ${colIndexToLetter(contextMenu.col)} 列`;
            return (
              <>
                {onSortColumn && (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        onSortColumn('asc', contextMenu.col);
                        setContextMenu(null);
                      }}
                      className="w-full px-3 py-1.5 hover:bg-slate-100 text-slate-700 flex items-center gap-2 cursor-pointer"
                    >
                      <ArrowUpAZ className="w-3.5 h-3.5 text-slate-500" />
                      <span className="truncate">「{colLabel}」升序排列</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onSortColumn('desc', contextMenu.col);
                        setContextMenu(null);
                      }}
                      className="w-full px-3 py-1.5 hover:bg-slate-100 text-slate-700 flex items-center gap-2 cursor-pointer"
                    >
                      <ArrowDownZA className="w-3.5 h-3.5 text-slate-500" />
                      <span className="truncate">「{colLabel}」降序排列</span>
                    </button>
                    <div className="my-1 border-t border-slate-100" />
                  </>
                )}
                <button
                  type="button"
                  onClick={() => {
                    setHeaderTitleDraft(sheet.colTypes?.[contextMenu.col]?.title?.trim() || '');
                    setEditingHeaderCol(contextMenu.col);
                    setContextMenu(null);
                  }}
                  className="w-full px-3 py-1.5 hover:bg-slate-100 text-slate-700 flex items-center gap-2 cursor-pointer"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5 text-slate-500" />
                  <span className="truncate">重命名表头...</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setTypeMenu({
                      col: contextMenu.col,
                      x: contextMenu.x,
                      y: contextMenu.y,
                    });
                    setContextMenu(null);
                  }}
                  className="w-full px-3 py-1.5 hover:bg-emerald-50 text-emerald-800 font-medium flex items-center gap-2 cursor-pointer"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  <span className="truncate">设定「{colLabel}」数据类型...</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    onGroupByColumn(contextMenu.col);
                    setContextMenu(null);
                  }}
                  className="w-full px-3 py-1.5 hover:bg-slate-100 text-slate-700 flex items-center gap-2 cursor-pointer"
                >
                  <Layers className="w-3.5 h-3.5 text-slate-500" />
                  <span className="truncate">按「{colLabel}」分组</span>
                </button>
                <div className="my-1 border-t border-slate-100" />
              </>
            );
          })()}

          {!readOnly && !contextMenu.isColHeader && (() => {
            const fullRowSelected =
              normSel.minCol === 0 && normSel.maxCol === sheet.colCount - 1;
            const targetRows: number[] = [];
            if (
              contextMenu.row >= normSel.minRow &&
              contextMenu.row <= normSel.maxRow &&
              (fullRowSelected || normSel.maxRow > normSel.minRow)
            ) {
              for (let rr = normSel.minRow; rr <= normSel.maxRow; rr++) {
                targetRows.push(rr);
              }
            } else {
              targetRows.push(contextMenu.row);
            }
            const isMulti = targetRows.length > 1;
            const rowHeightLabel = isMulti
              ? `设置第 ${targetRows[0] + 1}–${targetRows[targetRows.length - 1] + 1} 行行高...`
              : `设置第 ${targetRows[0] + 1} 行行高 (${Math.round(getRowHeight(targetRows[0]))}px)...`;

            return (
              <>
                {onOpenRowHeight && (
                  <button
                    type="button"
                    onClick={() => {
                      onOpenRowHeight(targetRows);
                      setContextMenu(null);
                    }}
                    className="w-full px-3 py-1.5 hover:bg-emerald-50 text-emerald-800 font-medium flex items-center gap-2 cursor-pointer"
                  >
                    <MoveVertical className="w-3.5 h-3.5 shrink-0" />
                    <span className="truncate">{rowHeightLabel}</span>
                  </button>
                )}
                {contextMenu.isRowHeader && (
                  <button
                    type="button"
                    onClick={() => {
                      const patch: Record<number, number> = {};
                      for (const rr of targetRows) {
                        patch[rr] = DEFAULT_ROW_HEIGHT;
                      }
                      onResizeSheet(undefined, patch);
                      setContextMenu(null);
                    }}
                    className="w-full px-3 py-1.5 hover:bg-slate-100 text-slate-700 flex items-center gap-2 cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                    <span className="truncate">恢复默认行高 ({DEFAULT_ROW_HEIGHT}px)</span>
                  </button>
                )}
                <div className="my-1 border-t border-slate-100" />
              </>
            );
          })()}
          <button
            type="button"
            disabled={!canCopy}
            onClick={() => {
              copySelectionToClipboard();
              setContextMenu(null);
            }}
            className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <Copy className="w-3.5 h-3.5 text-slate-500" />
            <span>{canCopy ? '复制 (Ctrl+C)' : '已禁止复制数据'}</span>
          </button>
          {!readOnly && (
            <>
              <button
                type="button"
                onClick={() => {
                  copySelectionToClipboard();
                  clearSelectionCells();
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <Scissors className="w-3.5 h-3.5 text-slate-500" />
                <span>剪切 (Ctrl+X)</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  handlePasteAction();
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <Clipboard className="w-3.5 h-3.5 text-slate-500" />
                <span>粘贴 (Ctrl+V)</span>
              </button>
            </>
          )}

          {!contextMenu.isColHeader && (
            <>
              <button
                type="button"
                onClick={() => {
                  onOpenCellComment({ row: contextMenu.row, col: contextMenu.col });
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-blue-50 text-blue-700 flex items-center gap-2 cursor-pointer"
              >
                <MessageSquare className="w-3.5 h-3.5" />
                <span>添加 / 查看单元格批注</span>
              </button>

              {(() => {
                const targetKey = cellKey(contextMenu.row, contextMenu.col);
                const targetCell = sheet.cells[targetKey];
                return (
                  <>
                    {targetCell?.image && (
                      <button
                        type="button"
                        onClick={() => {
                          setImageLightbox({
                            coord: { row: contextMenu.row, col: contextMenu.col },
                            image: targetCell.image!,
                          });
                          setContextMenu(null);
                        }}
                        className="w-full px-3 py-1.5 hover:bg-slate-100 text-slate-700 flex items-center gap-2 cursor-pointer"
                      >
                        <ExternalLink className="w-3.5 h-3.5 text-slate-500" />
                        <span>查看大图</span>
                      </button>
                    )}
                    {!readOnly && onUploadImageToCell && (
                      <button
                        type="button"
                        onClick={() => {
                          openImagePickerForCell({
                            row: contextMenu.row,
                            col: contextMenu.col,
                          });
                          setContextMenu(null);
                        }}
                        className="w-full px-3 py-1.5 hover:bg-emerald-50 text-emerald-800 flex items-center gap-2 cursor-pointer"
                      >
                        <ImagePlus className="w-3.5 h-3.5" />
                        <span>{targetCell?.image ? '替换单元格图片...' : '上传图片到单元格...'}</span>
                      </button>
                    )}
                  </>
                );
              })()}
            </>
          )}

          {!readOnly && (
            <>
              <div className="my-1 border-t border-slate-100" />

              <button
                type="button"
                onClick={() => {
                  onInsertRow(contextMenu.row);
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <ArrowUp className="w-3.5 h-3.5 text-slate-500" />
                <span>在上方插入 1 行</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  onInsertRow(contextMenu.row + 1);
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <ArrowDown className="w-3.5 h-3.5 text-slate-500" />
                <span>在下方插入 1 行</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteRow(contextMenu.row);
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-red-50 text-red-600 flex items-center gap-2 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>删除第 {contextMenu.row + 1} 行</span>
              </button>

              <div className="my-1 border-t border-slate-100" />

              <button
                type="button"
                onClick={() => {
                  onInsertCol(contextMenu.col);
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <ArrowLeft className="w-3.5 h-3.5 text-slate-500" />
                <span>在左侧插入 1 列</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  onInsertCol(contextMenu.col + 1);
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <ArrowRight className="w-3.5 h-3.5 text-slate-500" />
                <span>在右侧插入 1 列</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  onDeleteCol(contextMenu.col);
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-red-50 text-red-600 flex items-center gap-2 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                <span>删除第 {colIndexToLetter(contextMenu.col)} 列</span>
              </button>

              <div className="my-1 border-t border-slate-100" />

              <button
                type="button"
                onClick={() => {
                  clearSelectionCells();
                  setContextMenu(null);
                }}
                className="w-full px-3 py-1.5 hover:bg-slate-100 flex items-center gap-2 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5 text-slate-500" />
                <span>清空选中单元格内容</span>
              </button>
            </>
          )}
        </div>
      )}

      {/* Hidden File Input for Cell Image Upload */}
      <input
        ref={cellImageInputRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/gif"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          const target = pendingImageTarget || selection.start;
          if (file && onUploadImageToCell) {
            onUploadImageToCell(target, file);
          }
          setPendingImageTarget(null);
          e.target.value = '';
        }}
      />

      {/* Image Lightbox Modal */}
      {imageLightbox && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/65 flex items-center justify-center p-4"
          onClick={() => setImageLightbox(null)}
        >
          <div
            className="bg-white rounded-xl shadow-2xl border border-slate-200 max-w-[90vw] max-h-[88vh] flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-2.5 border-b border-slate-200 flex items-center justify-between gap-4 bg-slate-50">
              <div className="flex items-center gap-2 min-w-0">
                <span className="px-1.5 py-0.5 text-[11px] font-mono-tabular font-semibold bg-slate-200/80 text-slate-700 rounded">
                  {colIndexToLetter(imageLightbox.coord.col)}
                  {imageLightbox.coord.row + 1}
                </span>
                <span className="text-xs font-semibold text-slate-900 truncate max-w-[320px]">
                  {imageLightbox.image.name}
                </span>
                {typeof imageLightbox.image.size === 'number' && (
                  <span className="text-[11px] font-mono-tabular text-slate-400 shrink-0">
                    {(imageLightbox.image.size / 1024).toFixed(1)} KB
                  </span>
                )}
              </div>
              <button
                type="button"
                onClick={() => setImageLightbox(null)}
                data-tip="关闭大图预览"
                className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 bg-slate-900/5 flex items-center justify-center overflow-auto max-h-[70vh]">
              <img
                src={imageLightbox.image.url}
                alt={imageLightbox.image.name}
                className="max-w-full max-h-[64vh] object-contain rounded border border-slate-200 bg-white shadow-xs"
              />
            </div>

            <div className="px-4 py-2.5 border-t border-slate-200 bg-white flex items-center justify-end gap-2">
              <a
                href={imageLightbox.image.url}
                download={imageLightbox.image.name}
                data-tip="下载原图到本地"
                className="h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md flex items-center gap-1.5"
              >
                <Download className="w-3.5 h-3.5" />
                <span>下载图片</span>
              </a>
              {!readOnly && onUploadImageToCell && (
                <>
                  <button
                    type="button"
                    onClick={() => {
                      const coord = imageLightbox.coord;
                      setImageLightbox(null);
                      openImagePickerForCell(coord);
                    }}
                    data-tip="选择新图片替换当前单元格图片"
                    className="h-8 px-3 text-xs font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 hover:bg-emerald-100 rounded-md flex items-center gap-1.5 cursor-pointer"
                  >
                    <ImagePlus className="w-3.5 h-3.5" />
                    <span>替换图片</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const k = cellKey(imageLightbox.coord.row, imageLightbox.coord.col);
                      const existing = sheet.cells[k];
                      onApplyPatches([
                        {
                          key: k,
                          cell: existing?.style ? { raw: '', style: existing.style } : null,
                        },
                      ]);
                      setImageLightbox(null);
                    }}
                    data-tip="从单元格移除此图片"
                    className="h-8 px-3 text-xs font-medium text-red-600 bg-red-50 border border-red-200 hover:bg-red-100 rounded-md flex items-center gap-1.5 cursor-pointer"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>移除图片</span>
                  </button>
                </>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Comment Hover Preview Card */}
      {hoveredCommentCell &&
        !editingCell &&
        !contextMenu &&
        (() => {
          const list = commentsByCell[hoveredCommentCell.key];
          if (!list || list.length === 0) return null;
          const ordered = [...list].sort((a, b) => {
            if (Boolean(a.resolved) !== Boolean(b.resolved)) {
              return a.resolved ? 1 : -1;
            }
            return b.createdAt - a.createdAt;
          });
          const shown = ordered.slice(0, 3);
          const extraCount = ordered.length - shown.length;
          const openCount = ordered.filter((item) => !item.resolved).length;
          const cardW = 288;
          const estH = Math.min(260, 72 + shown.length * 56);
          const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
          const vh = typeof window !== 'undefined' ? window.innerHeight : 800;
          const left =
            hoveredCommentCell.rect.right + 10 + cardW <= vw - 12
              ? hoveredCommentCell.rect.right + 10
              : Math.max(12, hoveredCommentCell.rect.left - cardW - 10);
          const top = Math.max(
            12,
            Math.min(hoveredCommentCell.rect.top, vh - estH - 12)
          );

          return (
            <div
              style={{ left, top, width: cardW }}
              className="fixed z-50 pointer-events-none bg-white border border-slate-200 rounded-lg shadow-xl overflow-hidden text-xs"
            >
              <div className="px-3 py-1.5 bg-slate-50 border-b border-slate-100 flex items-center justify-between gap-2">
                <div className="flex items-center gap-1.5 font-semibold text-slate-800">
                  <MessageSquare className="w-3.5 h-3.5 text-blue-600 shrink-0" />
                  <span className="font-mono-tabular">
                    {colIndexToLetter(hoveredCommentCell.col)}
                    {hoveredCommentCell.row + 1}
                  </span>
                  <span className="text-slate-500 font-normal">批注</span>
                </div>
                <span className="text-[11px] font-mono-tabular text-slate-500">
                  {openCount > 0 ? `${openCount} 条待处理` : `已解决 (${ordered.length})`}
                </span>
              </div>

              <div className="divide-y divide-slate-100">
                {shown.map((cm) => {
                  const d = new Date(cm.createdAt);
                  const tm = `${String(d.getHours()).padStart(2, '0')}:${String(
                    d.getMinutes()
                  ).padStart(2, '0')}`;
                  return (
                    <div
                      key={cm.id}
                      className={`px-3 py-2 space-y-1 ${cm.resolved ? 'opacity-65' : ''}`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <div className="flex items-center gap-1.5 min-w-0">
                          <span
                            style={{ backgroundColor: cm.authorColor || '#2563eb' }}
                            className="w-4 h-4 rounded-full text-white text-[9px] font-semibold flex items-center justify-center shrink-0"
                          >
                            {cm.authorName.slice(0, 1)}
                          </span>
                          <span className="font-semibold text-slate-900 truncate">
                            {cm.authorName}
                          </span>
                          {cm.resolved && (
                            <span className="px-1 py-0.5 text-[10px] rounded bg-slate-100 text-slate-500 shrink-0">
                              已解决
                            </span>
                          )}
                        </div>
                        <span className="text-[10px] font-mono-tabular text-slate-400 shrink-0">
                          {tm}
                        </span>
                      </div>
                      <p className="text-xs text-slate-700 leading-relaxed whitespace-pre-wrap break-words line-clamp-3">
                        {cm.content}
                      </p>
                    </div>
                  );
                })}
              </div>

              <div className="px-3 py-1 bg-slate-50/70 border-t border-slate-100 flex items-center justify-between text-[10px] text-slate-400">
                <span>
                  {extraCount > 0 ? `另有 ${extraCount} 条批注` : '点击右下角蓝标或右键可回复'}
                </span>
              </div>
            </div>
          );
        })()}

      {/* Live Row Resize Pill */}
      {resizeTooltip && (
        <div
          style={{ left: resizeTooltip.x, top: resizeTooltip.y }}
          className="fixed z-50 pointer-events-none px-2 py-1 rounded bg-slate-900 text-white text-[11px] font-mono-tabular shadow-lg whitespace-nowrap"
        >
          {resizeTooltip.label}
        </div>
      )}
    </div>
  );
};

const PERSON_COLORS = ['#2563eb', '#059669', '#d97706', '#7c3aed', '#0891b2', '#db2777'];

function getPersonColor(name: string): string {
  let hash = 0;
  for (let i = 0; i < name.length; i++) {
    hash = (hash * 31 + name.charCodeAt(i)) | 0;
  }
  return PERSON_COLORS[Math.abs(hash) % PERSON_COLORS.length];
}
