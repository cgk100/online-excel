import { useCallback, useEffect, useRef, useState } from 'react';
import type {
  AuthSession,
  CellCoord,
  CellPatch,
  Collaborator,
  ColumnSchema,
  GroupRule,
  SelectionRange,
  SheetData,
  SheetPermission,
  WorkbookData,
  WsClientMessage,
  WsServerMessage,
} from '../types/spreadsheet';

export interface RemoteCellFlash {
  color: string;
  by: string;
  at: number;
}

export type ConnectionState = 'connecting' | 'connected' | 'reconnecting';

type HistoryEntry =
  | {
      kind: 'cells';
      sheetId: string;
      forward: CellPatch[];
      backward: CellPatch[];
    }
  | {
      kind: 'col_type';
      sheetId: string;
      col: number;
      forwardSchema: ColumnSchema;
      backwardSchema: ColumnSchema;
      forwardCellPatches?: CellPatch[];
      backwardCellPatches?: CellPatch[];
    };

function cloneSchema(schema?: ColumnSchema): ColumnSchema {
  if (!schema) return { type: 'general' };
  return {
    ...schema,
    options: schema.options ? [...schema.options] : undefined,
  };
}

function getGuestToken(): string | null {
  try {
    const token = new URLSearchParams(window.location.search).get('as')?.trim();
    return token ? token.slice(0, 24) : null;
  } catch {
    return null;
  }
}

function getOrCreateUserId(): string {
  const guestToken = getGuestToken();
  if (guestToken) {
    const sKey = `gridsync_guest_id_${guestToken}`;
    let id = sessionStorage.getItem(sKey);
    if (!id) {
      id = `u-${guestToken.replace(/[^a-zA-Z0-9_-]/g, '')}-${Math.random().toString(36).slice(2, 6)}`.slice(0, 32);
      sessionStorage.setItem(sKey, id);
    }
    return id;
  }
  const key = 'gridsync_user_id';
  let id = localStorage.getItem(key);
  if (!id) {
    id = `u-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
    localStorage.setItem(key, id);
  }
  return id;
}

function getOrCreateUserName(): string {
  const guestToken = getGuestToken();
  const surnames = ['林', '陈', '张', '周', '王', '陆', '沈', '苏'];
  const titles = ['产品经理', '数据分析师', '财务顾问', '研发工程师', '运营专员'];
  if (guestToken) {
    const sKey = `gridsync_guest_name_${guestToken}`;
    let name = sessionStorage.getItem(sKey);
    if (!name) {
      const s = surnames[Math.floor(Math.random() * surnames.length)];
      const t = titles[Math.floor(Math.random() * titles.length)];
      name = `${s}·${t}`;
      sessionStorage.setItem(sKey, name);
    }
    return name;
  }
  const key = 'gridsync_user_name';
  let name = localStorage.getItem(key);
  if (!name) {
    const s = surnames[Math.floor(Math.random() * surnames.length)];
    const t = titles[Math.floor(Math.random() * titles.length)];
    name = `${s}·${t}`;
    localStorage.setItem(key, name);
  }
  return name;
}

export function useCollaborativeWorkbook(
  docId: string,
  authSession: AuthSession | null,
  onAuthExpired?: () => void
) {
  const [workbook, setWorkbook] = useState<WorkbookData | null>(null);
  const [collaborators, setCollaborators] = useState<Collaborator[]>([]);
  const [selfClientId, setSelfClientId] = useState<string>('');
  const selfUserId = authSession?.user.id || '';
  const [connectionState, setConnectionState] = useState<ConnectionState>('connecting');
  const [userName, setUserName] = useState<string>(() => authSession?.user.name || '');
  const [canUndo, setCanUndo] = useState(false);
  const [canRedo, setCanRedo] = useState(false);
  const [recentlyUpdatedCells, setRecentlyUpdatedCells] = useState<Record<string, RemoteCellFlash>>({});
  const [lastPermissionError, setLastPermissionError] = useState<{ message: string; at: number } | null>(null);
  const [lastRestoreEvent, setLastRestoreEvent] = useState<{
    revision: number;
    actorName: string;
    at: number;
  } | null>(null);

  const wsRef = useRef<WebSocket | null>(null);
  const pendingQueueRef = useRef<WsClientMessage[]>([]);
  const reconnectAttemptRef = useRef(0);
  const reconnectTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const cursorThrottleRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const latestCursorMsgRef = useRef<WsClientMessage | null>(null);
  const workbookRef = useRef<WorkbookData | null>(null);
  const undoStackRef = useRef<HistoryEntry[]>([]);
  const redoStackRef = useRef<HistoryEntry[]>([]);
  const onAuthExpiredRef = useRef(onAuthExpired);
  onAuthExpiredRef.current = onAuthExpired;

  useEffect(() => {
    if (authSession?.user.name) {
      setUserName(authSession.user.name);
    }
  }, [authSession?.user.id, authSession?.user.name]);

  useEffect(() => {
    workbookRef.current = workbook;
  }, [workbook]);

  const syncHistoryFlags = useCallback(() => {
    setCanUndo(undoStackRef.current.length > 0);
    setCanRedo(redoStackRef.current.length > 0);
  }, []);

  const sendMessage = useCallback((msg: WsClientMessage) => {
    const ws = wsRef.current;
    if (ws && ws.readyState === WebSocket.OPEN) {
      ws.send(JSON.stringify(msg));
    } else {
      // Avoid queuing cursor moves while offline
      if (msg.type !== 'cursor:move' && msg.type !== 'cell:editing') {
        pendingQueueRef.current.push(msg);
      }
    }
  }, []);

  const authToken = authSession?.token || '';

  useEffect(() => {
    let disposed = false;
    undoStackRef.current = [];
    redoStackRef.current = [];
    syncHistoryFlags();
    setWorkbook(null);
    setCollaborators([]);
    pendingQueueRef.current = [];

    if (!authToken) {
      setConnectionState('connecting');
      return;
    }

    setConnectionState('connecting');

    function connect() {
      if (disposed) return;
      const protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const wsUrl = `${protocol}//${window.location.host}/ws?doc=${encodeURIComponent(docId)}&token=${encodeURIComponent(authToken)}`;
      const ws = new WebSocket(wsUrl);
      wsRef.current = ws;

      ws.onopen = () => {
        if (disposed) return;
        reconnectAttemptRef.current = 0;
        setConnectionState('connected');
        // Flush queued mutations
        if (pendingQueueRef.current.length > 0) {
          const queued = [...pendingQueueRef.current];
          pendingQueueRef.current = [];
          for (const item of queued) {
            ws.send(JSON.stringify(item));
          }
          ws.send(JSON.stringify({ type: 'sync:request' }));
        }
      };

      ws.onmessage = (event) => {
        if (disposed) return;
        let msg: WsServerMessage;
        try {
          msg = JSON.parse(event.data as string) as WsServerMessage;
        } catch {
          return;
        }

        switch (msg.type) {
          case 'init': {
            setWorkbook(msg.workbook);
            setCollaborators(msg.collaborators);
            setSelfClientId(msg.selfClientId);
            break;
          }
          case 'presence:update': {
            setCollaborators(msg.collaborators);
            break;
          }
          case 'cursor:moved': {
            setCollaborators((prev) =>
              prev.map((c) =>
                c.clientId === msg.clientId
                  ? { ...c, sheetId: msg.sheetId, selection: msg.selection, lastActiveAt: Date.now() }
                  : c
              )
            );
            break;
          }
          case 'cell:editing': {
            setCollaborators((prev) =>
              prev.map((c) =>
                c.clientId === msg.clientId
                  ? {
                      ...c,
                      sheetId: msg.sheetId,
                      editingCell: msg.cell,
                      editingValue: msg.value,
                      lastActiveAt: Date.now(),
                    }
                  : c
              )
            );
            break;
          }
          case 'cells:updated': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                updatedAt: msg.updatedAt,
                sheets: prev.sheets.map((s) => {
                  if (s.id !== msg.sheetId) return s;
                  const nextCells = { ...s.cells };
                  for (const patch of msg.patches) {
                    if (patch.cell === null) {
                      delete nextCells[patch.key];
                    } else {
                      nextCells[patch.key] = {
                        ...patch.cell,
                        updatedBy: msg.actorName || patch.cell.updatedBy,
                        updatedAt: msg.updatedAt,
                      };
                    }
                  }
                  return { ...s, cells: nextCells };
                }),
              };
            });

            if (msg.actorColor && msg.patches.length > 0 && msg.patches.length <= 60) {
              const now = Date.now();
              const flashKeys: string[] = [];
              setRecentlyUpdatedCells((prev) => {
                const next = { ...prev };
                for (const p of msg.patches) {
                  const fk = `${msg.sheetId}|${p.key}`;
                  flashKeys.push(fk);
                  next[fk] = {
                    color: msg.actorColor!,
                    by: msg.actorName || '协作者',
                    at: now,
                  };
                }
                return next;
              });
              setTimeout(() => {
                setRecentlyUpdatedCells((prev) => {
                  let changed = false;
                  const next = { ...prev };
                  for (const fk of flashKeys) {
                    if (next[fk] && next[fk].at === now) {
                      delete next[fk];
                      changed = true;
                    }
                  }
                  return changed ? next : prev;
                });
              }, 2000);
            }
            break;
          }
          case 'sheet:added': {
            setWorkbook((prev) => {
              if (!prev || prev.sheets.some((s) => s.id === msg.sheet.id)) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: [...prev.sheets, msg.sheet],
              };
            });
            break;
          }
          case 'sheet:renamed': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: prev.sheets.map((s) =>
                  s.id === msg.sheetId ? { ...s, name: msg.name } : s
                ),
              };
            });
            break;
          }
          case 'sheet:deleted': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: prev.sheets.filter((s) => s.id !== msg.sheetId),
              };
            });
            break;
          }
          case 'sheet:resized': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: prev.sheets.map((s) => {
                  if (s.id !== msg.sheetId) return s;
                  return {
                    ...s,
                    colWidths: msg.colWidths ? { ...s.colWidths, ...msg.colWidths } : s.colWidths,
                    rowHeights: msg.rowHeights ? { ...s.rowHeights, ...msg.rowHeights } : s.rowHeights,
                  };
                }),
              };
            });
            break;
          }
          case 'sheet:col_type_updated': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: prev.sheets.map((s) => {
                  if (s.id !== msg.sheetId) return s;
                  const nextColTypes = { ...(s.colTypes || {}) };
                  if (msg.schema.type === 'general' && !msg.schema.title?.trim()) {
                    delete nextColTypes[msg.col];
                  } else {
                    nextColTypes[msg.col] = msg.schema;
                  }
                  return { ...s, colTypes: nextColTypes };
                }),
              };
            });
            break;
          }
          case 'sheet:group_by_updated': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: prev.sheets.map((s) =>
                  s.id === msg.sheetId ? { ...s, groupBy: msg.groupBy } : s
                ),
              };
            });
            break;
          }
          case 'sheet:reordered': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              const byId = new Map(prev.sheets.map((s) => [s.id, s]));
              const next: SheetData[] = [];
              const seen = new Set<string>();
              for (const id of msg.sheetIds) {
                const s = byId.get(id);
                if (s && !seen.has(id)) {
                  next.push(s);
                  seen.add(id);
                }
              }
              for (const s of prev.sheets) {
                if (!seen.has(s.id)) next.push(s);
              }
              return {
                ...prev,
                revision: msg.revision,
                sheets: next,
              };
            });
            break;
          }
          case 'sheet:replaced': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              const exists = prev.sheets.some((s) => s.id === msg.sheet.id);
              return {
                ...prev,
                revision: msg.revision,
                sheets: exists
                  ? prev.sheets.map((s) => (s.id === msg.sheet.id ? msg.sheet : s))
                  : [...prev.sheets, msg.sheet],
              };
            });
            break;
          }
          case 'doc:renamed': {
            setWorkbook((prev) =>
              prev ? { ...prev, title: msg.title, revision: msg.revision } : prev
            );
            break;
          }
          case 'comment:added': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              const existing = prev.comments || [];
              if (existing.some((c) => c.id === msg.comment.id)) return prev;
              return {
                ...prev,
                revision: msg.revision,
                comments: [...existing, msg.comment],
              };
            });
            break;
          }
          case 'comment:updated': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              const existing = prev.comments || [];
              const exists = existing.some((c) => c.id === msg.comment.id);
              return {
                ...prev,
                revision: msg.revision,
                comments: exists
                  ? existing.map((c) => (c.id === msg.comment.id ? msg.comment : c))
                  : [...existing, msg.comment],
              };
            });
            break;
          }
          case 'comment:deleted': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                comments: (prev.comments || []).filter((c) => c.id !== msg.commentId),
              };
            });
            break;
          }
          case 'sheet:permission_updated': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              return {
                ...prev,
                revision: msg.revision,
                sheets: prev.sheets.map((s) =>
                  s.id === msg.sheetId ? { ...s, permission: msg.permission } : s
                ),
              };
            });
            break;
          }
          case 'permission:denied': {
            setLastPermissionError({ message: msg.message, at: Date.now() });
            break;
          }
          case 'activity:logged': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              const existing = prev.activities || [];
              if (existing.some((a) => a.id === msg.entry.id)) return prev;
              return {
                ...prev,
                activities: [msg.entry, ...existing].slice(0, 100),
              };
            });
            break;
          }
          case 'version:added': {
            setWorkbook((prev) => {
              if (!prev) return prev;
              const existing = prev.versions || [];
              if (existing.some((v) => v.id === msg.version.id)) return prev;
              return {
                ...prev,
                versions: [msg.version, ...existing].slice(0, 50),
              };
            });
            break;
          }
          case 'workbook:restored': {
            undoStackRef.current = [];
            redoStackRef.current = [];
            syncHistoryFlags();
            setWorkbook(msg.workbook);
            setLastRestoreEvent({
              revision: msg.restoredRevision,
              actorName: msg.actorName,
              at: Date.now(),
            });
            break;
          }
        }
      };

      ws.onclose = (ev) => {
        if (disposed) return;
        if (ev.code === 4001) {
          onAuthExpiredRef.current?.();
          return;
        }
        setConnectionState('reconnecting');
        const delay = Math.min(8000, 600 * Math.pow(1.6, reconnectAttemptRef.current));
        reconnectAttemptRef.current += 1;
        reconnectTimerRef.current = setTimeout(connect, delay);
      };
    }

    connect();

    return () => {
      disposed = true;
      if (reconnectTimerRef.current) clearTimeout(reconnectTimerRef.current);
      if (cursorThrottleRef.current) clearTimeout(cursorThrottleRef.current);
      wsRef.current?.close();
      wsRef.current = null;
    };
  }, [docId, authToken, syncHistoryFlags]);

  const applyPatchesLocalAndRemote = useCallback(
    (sheetId: string, patches: CellPatch[], recordHistory = true) => {
      if (patches.length === 0) return;

      const current = workbookRef.current;
      if (recordHistory && current) {
        const sheet = current.sheets.find((s) => s.id === sheetId);
        if (sheet) {
          const backward: CellPatch[] = patches.map((p) => ({
            key: p.key,
            cell: sheet.cells[p.key] ? { ...sheet.cells[p.key] } : null,
          }));
          undoStackRef.current.push({
            kind: 'cells',
            sheetId,
            forward: patches,
            backward,
          });
          if (undoStackRef.current.length > 80) undoStackRef.current.shift();
          redoStackRef.current = [];
          syncHistoryFlags();
        }
      }

      setWorkbook((prev) => {
        if (!prev) return prev;
        return {
          ...prev,
          updatedAt: Date.now(),
          sheets: prev.sheets.map((s) => {
            if (s.id !== sheetId) return s;
            const nextCells = { ...s.cells };
            for (const p of patches) {
              if (p.cell === null) {
                delete nextCells[p.key];
              } else {
                nextCells[p.key] = { ...p.cell, updatedBy: userName, updatedAt: Date.now() };
              }
            }
            return { ...s, cells: nextCells };
          }),
        };
      });

      sendMessage({
        type: 'cells:update',
        sheetId,
        patches,
      });
    },
    [sendMessage, syncHistoryFlags, userName]
  );

  const setColumnType = useCallback(
    (
      sheetId: string,
      col: number,
      schema: ColumnSchema,
      cellPatches?: CellPatch[],
      recordHistory = true
    ) => {
      const normalizedNext = cloneSchema(schema);
      const current = workbookRef.current;
      if (recordHistory && current) {
        const sheet = current.sheets.find((s) => s.id === sheetId);
        if (sheet) {
          const prevSchema = cloneSchema(sheet.colTypes?.[col]);
          const hasCellChanges = Boolean(cellPatches && cellPatches.length > 0);
          const schemaChanged =
            JSON.stringify(prevSchema) !== JSON.stringify(normalizedNext);
          if (schemaChanged || hasCellChanges) {
            const backwardCells: CellPatch[] | undefined = hasCellChanges
              ? cellPatches!.map((p) => ({
                  key: p.key,
                  cell: sheet.cells[p.key] ? { ...sheet.cells[p.key] } : null,
                }))
              : undefined;
            undoStackRef.current.push({
              kind: 'col_type',
              sheetId,
              col,
              forwardSchema: normalizedNext,
              backwardSchema: prevSchema,
              forwardCellPatches: hasCellChanges ? cellPatches : undefined,
              backwardCellPatches: backwardCells,
            });
            if (undoStackRef.current.length > 80) undoStackRef.current.shift();
            redoStackRef.current = [];
            syncHistoryFlags();
          }
        }
      }

      setWorkbook((prev) =>
        prev
          ? {
              ...prev,
              sheets: prev.sheets.map((s) => {
                if (s.id !== sheetId) return s;
                const nextColTypes = { ...(s.colTypes || {}) };
                if (normalizedNext.type === 'general' && !normalizedNext.title?.trim()) {
                  delete nextColTypes[col];
                } else {
                  nextColTypes[col] = normalizedNext;
                }
                let nextCells = s.cells;
                if (cellPatches && cellPatches.length > 0) {
                  nextCells = { ...s.cells };
                  for (const p of cellPatches) {
                    if (p.cell === null) {
                      delete nextCells[p.key];
                    } else {
                      nextCells[p.key] = { ...p.cell, updatedBy: userName, updatedAt: Date.now() };
                    }
                  }
                }
                return { ...s, colTypes: nextColTypes, cells: nextCells };
              }),
            }
          : prev
      );
      sendMessage({ type: 'sheet:col_type', sheetId, col, schema: normalizedNext });
      if (cellPatches && cellPatches.length > 0) {
        sendMessage({ type: 'cells:update', sheetId, patches: cellPatches });
      }
    },
    [sendMessage, syncHistoryFlags, userName]
  );

  const undo = useCallback(() => {
    const entry = undoStackRef.current.pop();
    if (!entry) return;
    redoStackRef.current.push(entry);
    syncHistoryFlags();
    if (entry.kind === 'cells') {
      applyPatchesLocalAndRemote(entry.sheetId, entry.backward, false);
    } else {
      setColumnType(
        entry.sheetId,
        entry.col,
        entry.backwardSchema,
        entry.backwardCellPatches,
        false
      );
    }
  }, [applyPatchesLocalAndRemote, setColumnType, syncHistoryFlags]);

  const redo = useCallback(() => {
    const entry = redoStackRef.current.pop();
    if (!entry) return;
    undoStackRef.current.push(entry);
    syncHistoryFlags();
    if (entry.kind === 'cells') {
      applyPatchesLocalAndRemote(entry.sheetId, entry.forward, false);
    } else {
      setColumnType(
        entry.sheetId,
        entry.col,
        entry.forwardSchema,
        entry.forwardCellPatches,
        false
      );
    }
  }, [applyPatchesLocalAndRemote, setColumnType, syncHistoryFlags]);

  const sendCursorMove = useCallback(
    (sheetId: string, selection: SelectionRange | null) => {
      const msg: WsClientMessage = { type: 'cursor:move', sheetId, selection };
      latestCursorMsgRef.current = msg;
      if (!cursorThrottleRef.current) {
        sendMessage(msg);
        cursorThrottleRef.current = setTimeout(() => {
          cursorThrottleRef.current = null;
          if (latestCursorMsgRef.current) {
            sendMessage(latestCursorMsgRef.current);
          }
        }, 45);
      }
    },
    [sendMessage]
  );

  const sendEditingState = useCallback(
    (sheetId: string, cell: CellCoord | null, value?: string) => {
      sendMessage({ type: 'cell:editing', sheetId, cell, value });
    },
    [sendMessage]
  );

  const addSheet = useCallback(
    (sheet: SheetData) => {
      setWorkbook((prev) =>
        prev ? { ...prev, sheets: [...prev.sheets, sheet] } : prev
      );
      sendMessage({ type: 'sheet:add', sheet });
    },
    [sendMessage]
  );

  const renameSheet = useCallback(
    (sheetId: string, name: string) => {
      const clean = name.trim();
      if (!clean) return;
      setWorkbook((prev) =>
        prev
          ? {
              ...prev,
              sheets: prev.sheets.map((s) => (s.id === sheetId ? { ...s, name: clean } : s)),
            }
          : prev
      );
      sendMessage({ type: 'sheet:rename', sheetId, name: clean });
    },
    [sendMessage]
  );

  const deleteSheet = useCallback(
    (sheetId: string) => {
      setWorkbook((prev) => {
        if (!prev || prev.sheets.length <= 1) return prev;
        return { ...prev, sheets: prev.sheets.filter((s) => s.id !== sheetId) };
      });
      sendMessage({ type: 'sheet:delete', sheetId });
    },
    [sendMessage]
  );

  const reorderSheets = useCallback(
    (sheetIds: string[]) => {
      setWorkbook((prev) => {
        if (!prev) return prev;
        const byId = new Map(prev.sheets.map((s) => [s.id, s]));
        const next: SheetData[] = [];
        const seen = new Set<string>();
        for (const id of sheetIds) {
          const s = byId.get(id);
          if (s && !seen.has(id)) {
            next.push(s);
            seen.add(id);
          }
        }
        for (const s of prev.sheets) {
          if (!seen.has(s.id)) next.push(s);
        }
        return { ...prev, sheets: next };
      });
      sendMessage({ type: 'sheet:reorder', sheetIds });
    },
    [sendMessage]
  );

  const resizeSheet = useCallback(
    (sheetId: string, colWidths?: Record<number, number>, rowHeights?: Record<number, number>) => {
      setWorkbook((prev) =>
        prev
          ? {
              ...prev,
              sheets: prev.sheets.map((s) => {
                if (s.id !== sheetId) return s;
                return {
                  ...s,
                  colWidths: colWidths ? { ...s.colWidths, ...colWidths } : s.colWidths,
                  rowHeights: rowHeights ? { ...s.rowHeights, ...rowHeights } : s.rowHeights,
                };
              }),
            }
          : prev
      );
      sendMessage({ type: 'sheet:resize', sheetId, colWidths, rowHeights });
    },
    [sendMessage]
  );



  const setGroupBy = useCallback(
    (sheetId: string, groupBy: GroupRule[]) => {
      const limited = groupBy.slice(0, 3);
      setWorkbook((prev) =>
        prev
          ? {
              ...prev,
              sheets: prev.sheets.map((s) =>
                s.id === sheetId ? { ...s, groupBy: limited } : s
              ),
            }
          : prev
      );
      sendMessage({ type: 'sheet:group_by', sheetId, groupBy: limited });
    },
    [sendMessage]
  );

  const replaceSheet = useCallback(
    (sheet: SheetData) => {
      setWorkbook((prev) => {
        if (!prev) return prev;
        const exists = prev.sheets.some((s) => s.id === sheet.id);
        return {
          ...prev,
          sheets: exists
            ? prev.sheets.map((s) => (s.id === sheet.id ? sheet : s))
            : [...prev.sheets, sheet],
        };
      });
      sendMessage({ type: 'sheet:replace', sheet });
    },
    [sendMessage]
  );

  const renameWorkbook = useCallback(
    (title: string) => {
      const clean = title.trim();
      if (!clean) return;
      setWorkbook((prev) => (prev ? { ...prev, title: clean } : prev));
      sendMessage({ type: 'doc:rename', title: clean });
    },
    [sendMessage]
  );

  const renameSelf = useCallback(
    (name: string) => {
      const clean = name.trim().slice(0, 24);
      if (!clean) return;
      const guestToken = getGuestToken();
      if (guestToken) {
        sessionStorage.setItem(`gridsync_guest_name_${guestToken}`, clean);
      } else {
        localStorage.setItem('gridsync_user_name', clean);
      }
      setUserName(clean);
      sendMessage({ type: 'user:rename', name: clean });
    },
    [sendMessage]
  );

  const updateSheetPermission = useCallback(
    (sheetId: string, permission: SheetPermission) => {
      setWorkbook((prev) =>
        prev
          ? {
              ...prev,
              sheets: prev.sheets.map((s) =>
                s.id === sheetId ? { ...s, permission } : s
              ),
            }
          : prev
      );
      sendMessage({ type: 'sheet:permission_update', sheetId, permission });
    },
    [sendMessage]
  );

  const addComment = useCallback(
    (sheetId: string, cellKeyStr: string, content: string, mentions?: string[]) => {
      const clean = content.trim();
      if (!clean) return;
      sendMessage({
        type: 'comment:add',
        sheetId,
        cellKey: cellKeyStr,
        content: clean,
        mentions,
      });
    },
    [sendMessage]
  );

  const resolveComment = useCallback(
    (commentId: string, resolved: boolean) => {
      sendMessage({ type: 'comment:resolve', commentId, resolved });
    },
    [sendMessage]
  );

  const deleteComment = useCallback(
    (commentId: string) => {
      sendMessage({ type: 'comment:delete', commentId });
    },
    [sendMessage]
  );

  const createVersion = useCallback(
    (label?: string) => {
      sendMessage({ type: 'version:create', label: label?.trim() || undefined });
    },
    [sendMessage]
  );

  const restoreVersion = useCallback(
    (versionId: string) => {
      sendMessage({ type: 'version:restore', versionId });
    },
    [sendMessage]
  );

  return {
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
    applyCellPatches: applyPatchesLocalAndRemote,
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
  };
}
