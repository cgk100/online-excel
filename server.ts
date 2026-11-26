import 'dotenv/config';
import express from 'express';
import http from 'http';
import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { fileURLToPath } from 'url';
import { WebSocketServer, WebSocket } from 'ws';
import type {
  ActivityEntry,
  CellComment,
  Collaborator,
  SheetData,
  SheetPermission,
  WorkbookData,
  WorkbookSummary,
  WorkbookVersion,
  WorkbookVersionKind,
  WorkbookVersionSheetStat,
  WsClientMessage,
  WsServerMessage,
} from './src/types/spreadsheet.ts';
import { createBlankWorkbook, createDefaultWorkbook, createEmptySheet } from './src/engine/seed.ts';
import { shiftFormulaReferences } from './src/engine/formula.ts';
import {
  canEditSheet,
  canViewSheet,
  getSheetPermissionLabel,
  redactSheetForRestrictedUser,
  resolveSheetRole,
} from './src/engine/permissions.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;
const DATA_DIR = path.join(__dirname, 'data');
const DATA_FILE = path.join(DATA_DIR, 'workbooks.json');
const USERS_FILE = path.join(DATA_DIR, 'users.json');
const UPLOADS_DIR = path.join(DATA_DIR, 'uploads');

const AUTH_SECRET = process.env.AUTH_SECRET || crypto.randomBytes(32).toString('hex');
const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000;

interface StoredUser {
  id: string;
  username: string;
  displayName: string;
  passwordHash: string;
  createdAt: number;
}

interface SessionPayload {
  sid: string;
  userId: string;
  name: string;
  username?: string;
  role: 'account' | 'alipay';
  exp: number;
}

const usersByUsername = new Map<string, StoredUser>();
const revokedSessionIds = new Set<string>();
const alipayStates = new Map<string, number>();
const alipayTickets = new Map<
  string,
  {
    token: string;
    user: { id: string; name: string; username?: string; role: 'alipay' };
    exp: number;
  }
>();

const COLLABORATOR_PALETTE = [
  '#2563eb', // Blue
  '#d97706', // Amber
  '#dc2626', // Crimson
  '#7c3aed', // Violet
  '#0891b2', // Cyan
  '#db2777', // Pink
  '#059669', // Emerald
  '#ea580c', // Orange
];

interface ClientConnection {
  ws: WebSocket;
  clientId: string;
  docId: string;
  collaborator: Collaborator;
}

const workbooks = new Map<string, WorkbookData>();
const rooms = new Map<string, Map<string, ClientConnection>>();
let persistTimer: ReturnType<typeof setTimeout> | null = null;

function createSalesTrackerWorkbook(): WorkbookData {
  const base = createBlankWorkbook('sales-tracker', '2026 华东区季度销售台账');
  const textStyle = { color: '#334155', align: 'left' as const, borderAll: true };
  const numStyle = { color: '#0f172a', align: 'right' as const, numberFormat: 'currency_cny' as const, borderAll: true };
  const pctStyle = { color: '#0f172a', align: 'right' as const, numberFormat: 'percent' as const, borderAll: true };

  base.sheets[0] = {
    ...createEmptySheet('sheet-sales', '季度业绩'),
    colWidths: { 0: 130, 1: 120, 2: 130, 3: 130, 4: 110, 5: 130 },
    rowHeights: {},
    colTypes: {
      0: { type: 'text', title: '区域分部' },
      1: { type: 'text', title: '客户经理' },
      2: { type: 'currency_cny', title: '季度目标' },
      3: { type: 'currency_cny', title: '实际签约' },
      4: { type: 'percent', title: '达成率' },
      5: { type: 'currency_cny', title: '超额差值' },
    },
    frozenRows: 0,
    cells: {
      '0,0': { raw: '上海核心区', style: textStyle },
      '0,1': { raw: '陆子昂', style: textStyle },
      '0,2': { raw: '1200000', style: numStyle },
      '0,3': { raw: '1385000', style: numStyle },
      '0,4': { raw: '=D1/C1', style: pctStyle },
      '0,5': { raw: '=D1-C1', style: numStyle },

      '1,0': { raw: '杭州大区', style: textStyle },
      '1,1': { raw: '顾清欢', style: textStyle },
      '1,2': { raw: '950000', style: numStyle },
      '1,3': { raw: '912000', style: numStyle },
      '1,4': { raw: '=D2/C2', style: pctStyle },
      '1,5': { raw: '=D2-C2', style: numStyle },

      '2,0': { raw: '苏州工业园', style: textStyle },
      '2,1': { raw: '沈知行', style: textStyle },
      '2,2': { raw: '800000', style: numStyle },
      '2,3': { raw: '864000', style: numStyle },
      '2,4': { raw: '=D3/C3', style: pctStyle },
      '2,5': { raw: '=D3-C3', style: numStyle },

      '3,0': { raw: '南京分部', style: textStyle },
      '3,1': { raw: '许嘉诚', style: textStyle },
      '3,2': { raw: '700000', style: numStyle },
      '3,3': { raw: '745000', style: numStyle },
      '3,4': { raw: '=D4/C4', style: pctStyle },
      '3,5': { raw: '=D4-C4', style: numStyle },

      '4,0': { raw: '华东合计', style: { ...textStyle, bold: true, bgColor: '#ecfdf5', color: '#065f46' } },
      '4,1': { raw: '=COUNTA(B1:B4)&" 位"', style: { ...textStyle, bold: true, bgColor: '#ecfdf5', color: '#065f46', align: 'center' } },
      '4,2': { raw: '=SUM(C1:C4)', style: { ...numStyle, bold: true, bgColor: '#ecfdf5', color: '#065f46' } },
      '4,3': { raw: '=SUM(D1:D4)', style: { ...numStyle, bold: true, bgColor: '#ecfdf5', color: '#065f46' } },
      '4,4': { raw: '=D5/C5', style: { ...pctStyle, bold: true, bgColor: '#ecfdf5', color: '#065f46' } },
      '4,5': { raw: '=SUM(F1:F4)', style: { ...numStyle, bold: true, bgColor: '#ecfdf5', color: '#065f46' } },
    },
  };
  return base;
}

function migrateLegacySeededHeaderRow(wb: WorkbookData): boolean {
  let changed = false;
  for (const sheet of wb.sheets) {
    if (sheet.frozenRows !== 1) continue;
    const hasAnyColTitle = Object.values(sheet.colTypes || {}).some((s) => Boolean(s?.title?.trim()));
    if (hasAnyColTitle) continue;
    const row0Entries = Object.entries(sheet.cells).filter(([k, cell]) => {
      if (!k.startsWith('0,')) return false;
      return Boolean(cell?.raw?.trim());
    });
    if (row0Entries.length === 0) continue;
    const allRow0StyledHeader = row0Entries.every(
      ([, cell]) => cell.style?.bgColor === '#f1f5f9' && cell.style?.bold === true
    );
    if (!allRow0StyledHeader) continue;

    if (!sheet.colTypes) sheet.colTypes = {};
    for (const [k, cell] of row0Entries) {
      const col = Number(k.split(',')[1]);
      const title = cell.raw.trim();
      if (!title) continue;
      sheet.colTypes[col] = {
        ...(sheet.colTypes[col] || { type: 'general' }),
        type: sheet.colTypes[col]?.type || 'general',
        title,
      };
    }

    const nextCells: Record<string, (typeof sheet.cells)[string]> = {};
    for (const [k, cell] of Object.entries(sheet.cells)) {
      const [rStr, cStr] = k.split(',');
      const r = Number(rStr);
      const c = Number(cStr);
      if (r === 0) continue;
      const nextRaw = cell.raw.startsWith('=')
        ? shiftFormulaReferences(cell.raw, -1, 0)
        : cell.raw;
      nextCells[`${r - 1},${c}`] = { ...cell, raw: nextRaw };
    }
    sheet.cells = nextCells;

    if (sheet.rowHeights) {
      const nextHeights: Record<number, number> = {};
      for (const [rStr, h] of Object.entries(sheet.rowHeights)) {
        const r = Number(rStr);
        if (r > 0) nextHeights[r - 1] = h;
      }
      sheet.rowHeights = nextHeights;
    }

    sheet.frozenRows = 0;
    changed = true;
  }
  return changed;
}

function loadWorkbooksFromDisk() {
  let migrated = false;
  try {
    if (fs.existsSync(DATA_FILE)) {
      const raw = fs.readFileSync(DATA_FILE, 'utf-8');
      const parsed = JSON.parse(raw) as Record<string, WorkbookData>;
      for (const [id, wb] of Object.entries(parsed)) {
        if (migrateLegacySeededHeaderRow(wb)) {
          migrated = true;
        }
        for (const s of wb.sheets) {
          if (s.frozenRows || s.frozenCols) {
            s.frozenRows = 0;
            s.frozenCols = 0;
            migrated = true;
          }
        }
        workbooks.set(id, wb);
      }
    }
  } catch (err) {
    console.error('Failed to load persisted workbooks:', err);
  }

  if (!workbooks.has('q4-budget')) {
    workbooks.set('q4-budget', createDefaultWorkbook('q4-budget'));
  }
  if (!workbooks.has('sales-tracker')) {
    workbooks.set('sales-tracker', createSalesTrackerWorkbook());
  }
  if (migrated) {
    schedulePersist();
  }
}

function loadUsersFromDisk() {
  try {
    if (fs.existsSync(USERS_FILE)) {
      const raw = fs.readFileSync(USERS_FILE, 'utf-8');
      const parsed = JSON.parse(raw) as StoredUser[];
      if (Array.isArray(parsed)) {
        for (const u of parsed) {
          if (u && typeof u.username === 'string' && typeof u.passwordHash === 'string') {
            usersByUsername.set(u.username.toLowerCase(), u);
          }
        }
      }
    }
  } catch (err) {
    console.error('Failed to load users:', err);
  }
}

function saveUsersToDisk() {
  try {
    if (!fs.existsSync(DATA_DIR)) {
      fs.mkdirSync(DATA_DIR, { recursive: true });
    }
    fs.writeFileSync(
      USERS_FILE,
      JSON.stringify(Array.from(usersByUsername.values()), null, 2),
      'utf-8'
    );
  } catch (err) {
    console.error('Failed to save users:', err);
  }
}

function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(password, salt, 64).toString('hex');
  return `${salt}:${derived}`;
}

function verifyPassword(password: string, stored: string): boolean {
  const parts = stored.split(':');
  if (parts.length !== 2) return false;
  const [salt, expectedHex] = parts;
  if (!salt || !expectedHex) return false;
  try {
    const derivedBuf = crypto.scryptSync(password, salt, 64);
    const expectedBuf = Buffer.from(expectedHex, 'hex');
    if (derivedBuf.length !== expectedBuf.length) return false;
    return crypto.timingSafeEqual(derivedBuf, expectedBuf);
  } catch {
    return false;
  }
}

function signSessionToken(user: {
  id: string;
  name: string;
  username?: string;
  role: 'account' | 'alipay';
}): string {
  const payload: SessionPayload = {
    sid: crypto.randomBytes(12).toString('hex'),
    userId: user.id,
    name: user.name,
    username: user.username,
    role: user.role,
    exp: Date.now() + SESSION_TTL_MS,
  };
  const body = Buffer.from(JSON.stringify(payload), 'utf-8').toString('base64url');
  const sig = crypto.createHmac('sha256', AUTH_SECRET).update(body).digest('base64url');
  return `${body}.${sig}`;
}

function verifySessionToken(token: string | undefined | null): SessionPayload | null {
  if (!token || typeof token !== 'string') return null;
  const dotIdx = token.indexOf('.');
  if (dotIdx <= 0) return null;
  const body = token.slice(0, dotIdx);
  const sig = token.slice(dotIdx + 1);
  if (!body || !sig) return null;
  try {
    const expectedSig = crypto
      .createHmac('sha256', AUTH_SECRET)
      .update(body)
      .digest('base64url');
    const sigBuf = Buffer.from(sig, 'utf-8');
    const expBuf = Buffer.from(expectedSig, 'utf-8');
    if (sigBuf.length !== expBuf.length || !crypto.timingSafeEqual(sigBuf, expBuf)) {
      return null;
    }
    const payload = JSON.parse(
      Buffer.from(body, 'base64url').toString('utf-8')
    ) as SessionPayload;
    if (!payload || !payload.userId || !payload.sid || !payload.exp) return null;
    if (payload.exp <= Date.now()) return null;
    if (revokedSessionIds.has(payload.sid)) return null;
    return payload;
  } catch {
    return null;
  }
}

function getAppBaseUrl(req: express.Request): string {
  const configured = (process.env.APP_URL || '').trim().replace(/\/+$/, '');
  if (configured && configured !== 'MY_APP_URL') {
    return configured;
  }
  const proto =
    typeof req.headers['x-forwarded-proto'] === 'string'
      ? req.headers['x-forwarded-proto'].split(',')[0].trim()
      : req.protocol || 'http';
  const host = req.get('host') || `localhost:${PORT}`;
  return `${proto}://${host}`;
}

function formatAlipayTimestamp(): string {
  const cnTime = new Date(Date.now() + 8 * 60 * 60 * 1000);
  const y = cnTime.getUTCFullYear();
  const m = String(cnTime.getUTCMonth() + 1).padStart(2, '0');
  const d = String(cnTime.getUTCDate()).padStart(2, '0');
  const hh = String(cnTime.getUTCHours()).padStart(2, '0');
  const mm = String(cnTime.getUTCMinutes()).padStart(2, '0');
  const ss = String(cnTime.getUTCSeconds()).padStart(2, '0');
  return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
}

function formatAlipayPrivateKeyPem(raw: string): string {
  const clean = raw.replace(/\\n/g, '\n').trim();
  if (clean.includes('-----BEGIN')) return clean;
  const wrapped = clean.replace(/\s+/g, '').match(/.{1,64}/g)?.join('\n') || clean;
  return `-----BEGIN PRIVATE KEY-----\n${wrapped}\n-----END PRIVATE KEY-----`;
}

function signAlipayGatewayParams(
  params: Record<string, string>,
  privateKeyRaw: string
): string {
  const sortedKeys = Object.keys(params)
    .filter((k) => k !== 'sign' && params[k] !== undefined && params[k] !== '')
    .sort();
  const signContent = sortedKeys.map((k) => `${k}=${params[k]}`).join('&');
  const pem = formatAlipayPrivateKeyPem(privateKeyRaw);
  const signer = crypto.createSign('RSA-SHA256');
  signer.update(signContent, 'utf8');
  return signer.sign(pem, 'base64');
}

async function callAlipayGateway(
  appId: string,
  privateKey: string,
  method: string,
  extraParams: Record<string, string>
): Promise<Record<string, unknown>> {
  const params: Record<string, string> = {
    app_id: appId,
    method,
    format: 'JSON',
    charset: 'utf-8',
    sign_type: 'RSA2',
    timestamp: formatAlipayTimestamp(),
    version: '1.0',
    ...extraParams,
  };
  params.sign = signAlipayGatewayParams(params, privateKey);

  const gateway = (process.env.ALIPAY_GATEWAY || 'https://openapi.alipay.com/gateway.do').trim();
  const form = new URLSearchParams(params);
  const resp = await fetch(`${gateway}?charset=utf-8`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded;charset=utf-8' },
    body: form.toString(),
  });
  if (!resp.ok) {
    throw new Error(`支付宝网关请求失败 (${resp.status})`);
  }
  return (await resp.json()) as Record<string, unknown>;
}

function extractBearerToken(req: express.Request): string | null {
  const auth = req.headers.authorization;
  if (!auth || !auth.startsWith('Bearer ')) return null;
  return auth.slice(7).trim() || null;
}

interface AuthenticatedRequest extends express.Request {
  authSession?: SessionPayload;
}

function requireAuth(
  req: AuthenticatedRequest,
  res: express.Response,
  next: express.NextFunction
) {
  const token = extractBearerToken(req);
  const session = verifySessionToken(token);
  if (!session) {
    res.status(401).json({ error: '登录状态已失效或未登录，请重新登录' });
    return;
  }
  req.authSession = session;
  next();
}

function schedulePersist() {
  if (persistTimer) return;
  persistTimer = setTimeout(() => {
    persistTimer = null;
    try {
      if (!fs.existsSync(DATA_DIR)) {
        fs.mkdirSync(DATA_DIR, { recursive: true });
      }
      const obj: Record<string, WorkbookData> = {};
      for (const [id, wb] of workbooks.entries()) {
        obj[id] = wb;
      }
      fs.writeFileSync(DATA_FILE, JSON.stringify(obj), 'utf-8');
    } catch (err) {
      console.error('Failed to persist workbooks:', err);
    }
  }, 400);
}

function getOrCreateWorkbook(docId: string): WorkbookData {
  const existing = workbooks.get(docId);
  if (existing) return existing;
  const fresh = createBlankWorkbook(docId, `协同表格 (${docId.slice(0, 8)})`);
  workbooks.set(docId, fresh);
  schedulePersist();
  return fresh;
}

function getRoom(docId: string): Map<string, ClientConnection> {
  let room = rooms.get(docId);
  if (!room) {
    room = new Map();
    rooms.set(docId, room);
  }
  return room;
}

function getCollaborators(docId: string): Collaborator[] {
  const room = rooms.get(docId);
  if (!room) return [];
  return Array.from(room.values()).map((c) => c.collaborator);
}

function sendJson(ws: WebSocket, msg: WsServerMessage) {
  if (ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify(msg));
  }
}

function countNonEmptyCells(sheet: SheetData): number {
  let count = 0;
  for (const cell of Object.values(sheet.cells || {})) {
    if (cell && cell.raw !== '') count++;
  }
  return count;
}

function buildSheetStats(sheets: SheetData[]): WorkbookVersionSheetStat[] {
  return sheets.map((s) => ({
    id: s.id,
    name: s.name,
    nonEmptyCells: countNonEmptyCells(s),
  }));
}

function sanitizeVersionForUser(
  wb: WorkbookData,
  version: WorkbookVersion,
  userId: string,
  includeSnapshots = false
): WorkbookVersion {
  const hiddenIds = new Set<string>();
  const snapshots = version.sheetSnapshots || [];
  for (const snap of snapshots) {
    const liveSheet = wb.sheets.find((s) => s.id === snap.id) || snap;
    if (resolveSheetRole(wb, liveSheet, userId) === 'none') {
      hiddenIds.add(snap.id);
    }
  }

  const sheetStats = (version.sheetStats || []).map((st) =>
    hiddenIds.has(st.id) ? { ...st, nonEmptyCells: 0 } : st
  );

  const sanitizedSnapshots = includeSnapshots
    ? snapshots.map((snap) =>
        hiddenIds.has(snap.id) ? redactSheetForRestrictedUser(snap) : snap
      )
    : undefined;

  return {
    id: version.id,
    revision: version.revision,
    kind: version.kind,
    label: version.label,
    summary: version.summary,
    actorName: version.actorName,
    actorColor: version.actorColor,
    createdAt: version.createdAt,
    workbookTitle: version.workbookTitle,
    sheetStats,
    ...(sanitizedSnapshots ? { sheetSnapshots: sanitizedSnapshots } : {}),
  };
}

function sanitizeWorkbookForUser(wb: WorkbookData, userId: string): WorkbookData {
  const hiddenSheetIds = new Set<string>();
  const sheets = wb.sheets.map((s) => {
    const role = resolveSheetRole(wb, s, userId);
    if (role === 'none') {
      hiddenSheetIds.add(s.id);
      return redactSheetForRestrictedUser(s);
    }
    return s;
  });

  const versions = (wb.versions || []).map((v) =>
    sanitizeVersionForUser(wb, v, userId, false)
  );

  if (hiddenSheetIds.size === 0) {
    return { ...wb, sheets, versions };
  }

  return {
    ...wb,
    sheets,
    versions,
    comments: (wb.comments || []).filter((c) => !hiddenSheetIds.has(c.sheetId)),
    activities: (wb.activities || []).filter((a) => !a.sheetId || !hiddenSheetIds.has(a.sheetId)),
  };
}

function broadcastRoom(docId: string, msg: WsServerMessage, excludeClientId?: string) {
  const room = rooms.get(docId);
  if (!room) return;
  const payload = JSON.stringify(msg);
  for (const conn of room.values()) {
    if (excludeClientId && conn.clientId === excludeClientId) continue;
    if (conn.ws.readyState === WebSocket.OPEN) {
      conn.ws.send(payload);
    }
  }
}

function broadcastSheetVisibleRoom(
  docId: string,
  wb: WorkbookData,
  sheet: SheetData,
  msg: WsServerMessage,
  excludeClientId?: string
) {
  const room = rooms.get(docId);
  if (!room) return;
  const payload = JSON.stringify(msg);
  for (const conn of room.values()) {
    if (excludeClientId && conn.clientId === excludeClientId) continue;
    if (!canViewSheet(resolveSheetRole(wb, sheet, conn.collaborator.userId))) continue;
    if (conn.ws.readyState === WebSocket.OPEN) {
      conn.ws.send(payload);
    }
  }
}

function sanitizeId(raw: string): string {
  return raw.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 48) || 'q4-budget';
}

function colIdxToLetters(col: number): string {
  let n = col + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || 'A';
}

function formatCellKeyAddr(key: string): string {
  const [rStr, cStr] = key.split(',');
  const r = Number(rStr);
  const c = Number(cStr);
  if (!Number.isFinite(r) || !Number.isFinite(c)) return key;
  return `${colIdxToLetters(c)}${r + 1}`;
}

function recordActivity(
  docId: string,
  wb: WorkbookData,
  conn: ClientConnection,
  input: Omit<ActivityEntry, 'id' | 'actorName' | 'actorColor' | 'createdAt'>
) {
  const entry: ActivityEntry = {
    id: `act-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    actorName: conn.collaborator.name,
    actorColor: conn.collaborator.color,
    createdAt: Date.now(),
    ...input,
  };
  if (!Array.isArray(wb.activities)) wb.activities = [];
  wb.activities = [entry, ...wb.activities].slice(0, 100);

  if (input.sheetId) {
    const sheet = wb.sheets.find((s) => s.id === input.sheetId);
    if (sheet) {
      broadcastSheetVisibleRoom(docId, wb, sheet, { type: 'activity:logged', entry });
      return;
    }
  }
  broadcastRoom(docId, { type: 'activity:logged', entry });
}

function captureVersionSnapshot(
  docId: string,
  wb: WorkbookData,
  opts: {
    kind: WorkbookVersionKind;
    label?: string;
    summary: string;
    actorName: string;
    actorColor: string;
    actorUserId: string;
    createdAt?: number;
  }
): WorkbookVersion {
  const clonedSheets = structuredClone(wb.sheets);
  const version: WorkbookVersion = {
    id: `ver-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    revision: wb.revision,
    kind: opts.kind,
    label: opts.label,
    summary: opts.summary,
    actorName: opts.actorName,
    actorColor: opts.actorColor,
    actorUserId: opts.actorUserId,
    createdAt: opts.createdAt ?? Date.now(),
    workbookTitle: wb.title,
    sheetStats: buildSheetStats(clonedSheets),
    sheetSnapshots: clonedSheets,
  };

  if (!Array.isArray(wb.versions)) wb.versions = [];
  wb.versions = [version, ...wb.versions];

  // Keep up to 40 snapshots, pruning oldest 'auto' entries first
  while (wb.versions.length > 40) {
    let removeIdx = -1;
    for (let i = wb.versions.length - 1; i >= 0; i--) {
      if (wb.versions[i].kind === 'auto') {
        removeIdx = i;
        break;
      }
    }
    if (removeIdx === -1) {
      if (wb.versions.length > 50) {
        wb.versions.pop();
      } else {
        break;
      }
    } else {
      wb.versions.splice(removeIdx, 1);
    }
  }

  const room = rooms.get(docId);
  if (room) {
    for (const c of room.values()) {
      sendJson(c.ws, {
        type: 'version:added',
        version: sanitizeVersionForUser(wb, version, c.collaborator.userId, false),
      });
    }
  }
  return version;
}

function ensureInitialBaselineVersion(
  docId: string,
  wb: WorkbookData,
  conn: ClientConnection
) {
  if (Array.isArray(wb.versions) && wb.versions.length > 0) return;
  captureVersionSnapshot(docId, wb, {
    kind: 'initial',
    label: '初始版本',
    summary: '首次编辑前的原始数据快照',
    actorName: wb.ownerName || conn.collaborator.name,
    actorColor: conn.collaborator.color,
    actorUserId: wb.ownerId || conn.collaborator.userId,
    createdAt: Math.min(Date.now() - 1, wb.updatedAt || Date.now() - 1),
  });
}

function maybeAutoSnapshot(
  docId: string,
  wb: WorkbookData,
  conn: ClientConnection,
  summary: string,
  force = false
) {
  const latest = wb.versions?.[0];
  const now = Date.now();
  const shouldSnap =
    force ||
    !latest ||
    now - latest.createdAt >= 20_000 ||
    (latest.actorUserId && latest.actorUserId !== conn.collaborator.userId);
  if (!shouldSnap) return;
  captureVersionSnapshot(docId, wb, {
    kind: 'auto',
    summary,
    actorName: conn.collaborator.name,
    actorColor: conn.collaborator.color,
    actorUserId: conn.collaborator.userId,
    createdAt: now,
  });
}

async function startServer() {
  loadWorkbooksFromDisk();
  loadUsersFromDisk();

  const app = express();
  app.use(express.json({ limit: '10mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.post('/api/auth/register', (req, res) => {
    const rawUsername = typeof req.body?.username === 'string' ? req.body.username.trim() : '';
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    const rawDisplay = typeof req.body?.displayName === 'string' ? req.body.displayName.trim() : '';

    if (!/^[a-zA-Z0-9_.\-@]{2,32}$/.test(rawUsername)) {
      res.status(400).json({ error: '账号需为 2–32 位字母、数字或 _.-@ 字符' });
      return;
    }
    if (password.length < 6 || password.length > 72) {
      res.status(400).json({ error: '密码长度需在 6–72 位之间' });
      return;
    }

    const key = rawUsername.toLowerCase();
    if (usersByUsername.has(key)) {
      res.status(409).json({ error: '该账号已注册，请直接登录' });
      return;
    }

    const displayName = (rawDisplay || rawUsername).slice(0, 24);
    const user: StoredUser = {
      id: `u-${crypto.randomBytes(6).toString('hex')}`,
      username: key,
      displayName,
      passwordHash: hashPassword(password),
      createdAt: Date.now(),
    };
    usersByUsername.set(key, user);
    saveUsersToDisk();

    const authUser = {
      id: user.id,
      name: user.displayName,
      username: user.username,
      role: 'account' as const,
    };
    const token = signSessionToken(authUser);
    res.status(201).json({ token, user: authUser });
  });

  app.post('/api/auth/login', (req, res) => {
    const rawUsername = typeof req.body?.username === 'string' ? req.body.username.trim() : '';
    const password = typeof req.body?.password === 'string' ? req.body.password : '';
    if (!rawUsername || !password) {
      res.status(400).json({ error: '请输入账号和密码' });
      return;
    }

    const user = usersByUsername.get(rawUsername.toLowerCase());
    if (!user || !verifyPassword(password, user.passwordHash)) {
      res.status(401).json({ error: '账号或密码错误' });
      return;
    }

    const authUser = {
      id: user.id,
      name: user.displayName,
      username: user.username,
      role: 'account' as const,
    };
    const token = signSessionToken(authUser);
    res.json({ token, user: authUser });
  });

  app.get('/api/auth/alipay/url', (req, res) => {
    const appId = (process.env.ALIPAY_APP_ID || '').trim();
    const privateKey = (process.env.ALIPAY_PRIVATE_KEY || '').trim();
    const redirectUri = `${getAppBaseUrl(req)}/auth/alipay/callback`;

    if (!appId || !privateKey) {
      res.status(503).json({
        configured: false,
        callbackUrl: redirectUri,
        error:
          '尚未配置支付宝应用凭证（ALIPAY_APP_ID / ALIPAY_PRIVATE_KEY），请在运行环境 Secrets 中配置后再使用支付宝一键登录。',
      });
      return;
    }

    const state = crypto.randomBytes(16).toString('hex');
    alipayStates.set(state, Date.now() + 10 * 60 * 1000);
    // Prune expired states
    const now = Date.now();
    for (const [k, exp] of alipayStates.entries()) {
      if (exp <= now) alipayStates.delete(k);
    }

    const authBase = (
      process.env.ALIPAY_AUTH_URL || 'https://openauth.alipay.com/oauth2/publicAppAuthorize.htm'
    ).trim();
    const qs = new URLSearchParams({
      app_id: appId,
      scope: 'auth_user',
      redirect_uri: redirectUri,
      state,
    });
    res.json({
      configured: true,
      url: `${authBase}?${qs.toString()}`,
      callbackUrl: redirectUri,
    });
  });

  app.get(['/auth/alipay/callback', '/auth/alipay/callback/'], async (req, res) => {
    const sendPopupResult = (payload: Record<string, unknown>, message: string) => {
      const safeJson = JSON.stringify(payload).replace(/</g, '\\u003c');
      const safeMsg = message
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
      res.setHeader('Content-Type', 'text/html; charset=utf-8');
      res.send(`<!doctype html>
<html lang="zh-CN">
  <head><meta charset="utf-8" /><title>支付宝登录 - 元启表格</title></head>
  <body style="font-family:sans-serif;padding:32px;color:#0f172a;text-align:center;">
    <p style="font-size:14px;">${safeMsg}</p>
    <script>
      (function () {
        var data = ${safeJson};
        if (window.opener) {
          window.opener.postMessage(data, '*');
          setTimeout(function () { window.close(); }, 300);
        } else {
          window.location.href = '/';
        }
      })();
    </script>
  </body>
</html>`);
    };

    const state = typeof req.query.state === 'string' ? req.query.state : '';
    const authCode =
      typeof req.query.auth_code === 'string'
        ? req.query.auth_code
        : typeof req.query.code === 'string'
        ? req.query.code
        : '';

    const stateExp = alipayStates.get(state);
    alipayStates.delete(state);
    if (!state || !stateExp || stateExp <= Date.now()) {
      sendPopupResult(
        { type: 'ALIPAY_OAUTH_ERROR', error: '支付宝登录校验状态已过期，请重试' },
        '登录状态已过期，正在关闭窗口...'
      );
      return;
    }

    if (!authCode) {
      sendPopupResult(
        { type: 'ALIPAY_OAUTH_ERROR', error: '未获取到支付宝授权码，已取消登录' },
        '未完成支付宝授权，正在关闭窗口...'
      );
      return;
    }

    const appId = (process.env.ALIPAY_APP_ID || '').trim();
    const privateKey = (process.env.ALIPAY_PRIVATE_KEY || '').trim();
    if (!appId || !privateKey) {
      sendPopupResult(
        { type: 'ALIPAY_OAUTH_ERROR', error: '服务端未配置支付宝应用密钥' },
        '支付宝登录配置未完成'
      );
      return;
    }

    try {
      const tokenPayload = await callAlipayGateway(
        appId,
        privateKey,
        'alipay.system.oauth.token',
        {
          grant_type: 'authorization_code',
          code: authCode,
        }
      );
      const tokenResp = tokenPayload.alipay_system_oauth_token_response as
        | { access_token?: string; user_id?: string; open_id?: string; sub_msg?: string; msg?: string }
        | undefined;

      if (!tokenResp?.access_token) {
        const errResp = tokenPayload.error_response as { sub_msg?: string; msg?: string } | undefined;
        throw new Error(errResp?.sub_msg || errResp?.msg || '换取支付宝访问令牌失败');
      }

      const alipayId = tokenResp.user_id || tokenResp.open_id || crypto.randomBytes(6).toString('hex');
      let nickName = '支付宝用户';

      try {
        const infoPayload = await callAlipayGateway(
          appId,
          privateKey,
          'alipay.user.info.share',
          { auth_token: tokenResp.access_token }
        );
        const infoResp = infoPayload.alipay_user_info_share_response as
          | { nick_name?: string; user_name?: string }
          | undefined;
        if (infoResp?.nick_name?.trim()) {
          nickName = infoResp.nick_name.trim().slice(0, 24);
        } else if (infoResp?.user_name?.trim()) {
          nickName = infoResp.user_name.trim().slice(0, 24);
        }
      } catch {
        // If basic scope only returns user_id/open_id without userinfo permission, continue with fallback name
      }

      const authUser = {
        id: `alipay-${alipayId}`.slice(0, 32),
        name: nickName,
        username: `alipay_${String(alipayId).slice(-6)}`,
        role: 'alipay' as const,
      };
      const sessionToken = signSessionToken(authUser);
      const ticket = crypto.randomBytes(16).toString('hex');
      alipayTickets.set(ticket, {
        token: sessionToken,
        user: authUser,
        exp: Date.now() + 60 * 1000,
      });

      sendPopupResult(
        { type: 'ALIPAY_OAUTH_SUCCESS', ticket },
        '支付宝授权成功，正在进入元启表格...'
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : '支付宝授权验证失败';
      sendPopupResult({ type: 'ALIPAY_OAUTH_ERROR', error: msg }, msg);
    }
  });

  app.post('/api/auth/alipay/exchange', (req, res) => {
    const ticket = typeof req.body?.ticket === 'string' ? req.body.ticket : '';
    const record = alipayTickets.get(ticket);
    alipayTickets.delete(ticket);
    if (!record || record.exp <= Date.now()) {
      res.status(401).json({ error: '支付宝登录凭据已失效，请重新授权登录' });
      return;
    }
    res.json({ token: record.token, user: record.user });
  });

  app.post('/api/auth/logout', (req, res) => {
    const token = extractBearerToken(req);
    const session = verifySessionToken(token);
    if (session) {
      revokedSessionIds.add(session.sid);
    }
    res.json({ ok: true });
  });

  app.get('/api/auth/me', requireAuth, (req: AuthenticatedRequest, res) => {
    const s = req.authSession!;
    res.json({
      user: {
        id: s.userId,
        name: s.name,
        username: s.username,
        role: s.role,
      },
    });
  });

  app.post('/api/uploads/image', requireAuth, (req, res) => {
    const dataUrl = typeof req.body?.dataUrl === 'string' ? req.body.dataUrl : '';
    const rawName = typeof req.body?.name === 'string' ? req.body.name.trim() : '';
    const match = /^data:image\/(png|jpeg|jpg|webp|gif);base64,([A-Za-z0-9+/=]+)$/.exec(dataUrl);
    if (!match) {
      res.status(400).json({ error: '仅支持 PNG、JPG、WEBP 或 GIF 图片格式' });
      return;
    }

    const subtype = match[1].toLowerCase();
    const ext = subtype === 'jpeg' ? 'jpg' : subtype;
    const mimeType = `image/${subtype === 'jpg' ? 'jpeg' : subtype}`;
    const buffer = Buffer.from(match[2], 'base64');
    if (buffer.length === 0 || buffer.length > 5 * 1024 * 1024) {
      res.status(400).json({ error: '单张图片大小需在 5 MB 以内' });
      return;
    }

    try {
      if (!fs.existsSync(UPLOADS_DIR)) {
        fs.mkdirSync(UPLOADS_DIR, { recursive: true });
      }
      const filename = `img-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}.${ext}`;
      fs.writeFileSync(path.join(UPLOADS_DIR, filename), buffer);
      const cleanName = (rawName || `image.${ext}`).replace(/[/\\]/g, '').slice(0, 80) || `image.${ext}`;
      res.status(201).json({
        image: {
          url: `/api/uploads/${filename}`,
          name: cleanName,
          mimeType,
          size: buffer.length,
        },
      });
    } catch (err) {
      console.error('Image upload write failed:', err);
      res.status(500).json({ error: '图片保存失败，请重试' });
    }
  });

  app.get('/api/uploads/:filename', (req, res) => {
    const filename = req.params.filename;
    if (!/^[a-zA-Z0-9_-]+\.(png|jpg|jpeg|webp|gif)$/.test(filename)) {
      res.status(400).json({ error: '无效的图片文件名' });
      return;
    }
    const filePath = path.join(UPLOADS_DIR, filename);
    if (!fs.existsSync(filePath)) {
      res.status(404).json({ error: '图片不存在' });
      return;
    }
    res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
    res.sendFile(filePath);
  });

  app.get('/api/workbooks', requireAuth, (_req, res) => {
    const list: WorkbookSummary[] = Array.from(workbooks.values())
      .map((wb) => ({
        id: wb.id,
        title: wb.title,
        updatedAt: wb.updatedAt,
        sheetCount: wb.sheets.length,
        activeUsers: rooms.get(wb.id)?.size ?? 0,
      }))
      .sort((a, b) => b.updatedAt - a.updatedAt);
    res.json({ workbooks: list });
  });

  app.post('/api/workbooks', requireAuth, (req: AuthenticatedRequest, res) => {
    const rawTitle = typeof req.body?.title === 'string' ? req.body.title.trim() : '';
    const title = rawTitle || '未命名协同表格';
    const authUser = req.authSession!;
    const id = `doc-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
    const wb = createBlankWorkbook(id, title);
    wb.ownerId = authUser.userId;
    wb.ownerName = authUser.name;
    workbooks.set(id, wb);
    schedulePersist();
    res.status(201).json({ workbook: wb });
  });

  app.delete('/api/workbooks/:id', requireAuth, (req: AuthenticatedRequest, res) => {
    const id = sanitizeId(req.params.id);
    if (id === 'q4-budget') {
      res.status(400).json({ error: '默认示例文档不可删除' });
      return;
    }
    const wb = workbooks.get(id);
    if (wb && wb.ownerId && wb.ownerId !== req.authSession!.userId) {
      res.status(403).json({ error: '仅工作簿创建者可删除此工作簿' });
      return;
    }
    workbooks.delete(id);
    schedulePersist();
    res.json({ ok: true });
  });

  app.get('/api/workbooks/:id/versions/:versionId', requireAuth, (req: AuthenticatedRequest, res) => {
    const id = sanitizeId(req.params.id);
    const wb = workbooks.get(id);
    if (!wb) {
      res.status(404).json({ error: '未找到工作簿' });
      return;
    }
    const version = (wb.versions || []).find((v) => v.id === req.params.versionId);
    if (!version) {
      res.status(404).json({ error: '未找到指定历史版本' });
      return;
    }
    const userId = req.authSession!.userId;
    res.json({ version: sanitizeVersionForUser(wb, version, userId, true) });
  });

  const server = http.createServer(app);
  const wss = new WebSocketServer({ noServer: true });

  server.on('upgrade', (request, socket, head) => {
    try {
      const url = new URL(request.url || '/', `http://${request.headers.host || 'localhost'}`);
      if (url.pathname === '/ws') {
        wss.handleUpgrade(request, socket, head, (ws) => {
          wss.emit('connection', ws, request);
        });
      }
      // Let Vite HMR or other upgrade handlers handle non-/ws paths
    } catch {
      socket.destroy();
    }
  });

  wss.on('connection', (ws, request) => {
    const url = new URL(request.url || '/', `http://${request.headers.host || 'localhost'}`);
    const token = url.searchParams.get('token');
    const session = verifySessionToken(token);
    if (!session) {
      ws.close(4001, 'Unauthorized');
      return;
    }
    const docId = sanitizeId(url.searchParams.get('doc') || 'q4-budget');
    const userId = session.userId.slice(0, 32);
    const rawName = (session.name || '').trim().slice(0, 24);
    const clientId = `c-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;

    const wb = getOrCreateWorkbook(docId);
    const room = getRoom(docId);
    const color = COLLABORATOR_PALETTE[room.size % COLLABORATOR_PALETTE.length];

    if (!wb.ownerId) {
      wb.ownerId = userId;
      wb.ownerName = rawName || '创建者';
      schedulePersist();
    } else if (wb.ownerId === userId && rawName && wb.ownerName !== rawName) {
      wb.ownerName = rawName;
      schedulePersist();
    }

    const firstVisibleSheet =
      wb.sheets.find((s) => canViewSheet(resolveSheetRole(wb, s, userId))) || wb.sheets[0];

    const collaborator: Collaborator = {
      clientId,
      userId,
      name: rawName || `协作者 ${room.size + 1}`,
      color,
      sheetId: firstVisibleSheet?.id || 'sheet-1',
      selection: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      editingCell: null,
      lastActiveAt: Date.now(),
    };

    const conn: ClientConnection = { ws, clientId, docId, collaborator };
    room.set(clientId, conn);

    sendJson(ws, {
      type: 'init',
      workbook: sanitizeWorkbookForUser(wb, userId),
      collaborators: getCollaborators(docId),
      selfClientId: clientId,
    });

    broadcastRoom(
      docId,
      {
        type: 'presence:update',
        collaborators: getCollaborators(docId),
      },
      clientId
    );

    ws.on('message', (rawBuf) => {
      let msg: WsClientMessage;
      try {
        msg = JSON.parse(rawBuf.toString()) as WsClientMessage;
      } catch {
        return;
      }

      const currentWb = getOrCreateWorkbook(docId);
      conn.collaborator.lastActiveAt = Date.now();

      const rejectSheetEdit = (sheet: SheetData, message = '您没有此工作表的编辑权限') => {
        const role = resolveSheetRole(currentWb, sheet, conn.collaborator.userId);
        sendJson(ws, { type: 'permission:denied', sheetId: sheet.id, message });
        sendJson(ws, {
          type: 'sheet:replaced',
          clientId,
          sheet: canViewSheet(role) ? sheet : redactSheetForRestrictedUser(sheet),
          revision: currentWb.revision,
        });
      };

      switch (msg.type) {
        case 'sync:request': {
          sendJson(ws, {
            type: 'init',
            workbook: sanitizeWorkbookForUser(currentWb, conn.collaborator.userId),
            collaborators: getCollaborators(docId),
            selfClientId: clientId,
          });
          break;
        }
        case 'cursor:move': {
          conn.collaborator.sheetId = msg.sheetId;
          conn.collaborator.selection = msg.selection;
          broadcastRoom(
            docId,
            {
              type: 'cursor:moved',
              clientId,
              sheetId: msg.sheetId,
              selection: msg.selection,
            },
            clientId
          );
          break;
        }
        case 'cell:editing': {
          conn.collaborator.sheetId = msg.sheetId;
          conn.collaborator.editingCell = msg.cell;
          conn.collaborator.editingValue = msg.value;
          broadcastRoom(
            docId,
            {
              type: 'cell:editing',
              clientId,
              sheetId: msg.sheetId,
              cell: msg.cell,
              value: msg.value,
            },
            clientId
          );
          break;
        }
        case 'cells:update': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          if (!sheet || !Array.isArray(msg.patches)) break;
          if (!canEditSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            rejectSheetEdit(sheet);
            break;
          }
          const now = Date.now();
          const changedDiffs: { key: string; col: number; oldRaw: string; newRaw: string }[] = [];

          for (const patch of msg.patches) {
            if (!patch || typeof patch.key !== 'string') continue;
            const prevRaw = sheet.cells[patch.key]?.raw ?? '';
            const nextRaw = patch.cell === null ? '' : patch.cell.raw ?? '';
            if (prevRaw !== nextRaw) {
              const [, cStr] = patch.key.split(',');
              changedDiffs.push({
                key: patch.key,
                col: Number(cStr) || 0,
                oldRaw: prevRaw,
                newRaw: nextRaw,
              });
            }
          }

          if (changedDiffs.length > 0) {
            ensureInitialBaselineVersion(docId, currentWb, conn);
          }

          for (const patch of msg.patches) {
            if (!patch || typeof patch.key !== 'string') continue;
            if (patch.cell === null) {
              delete sheet.cells[patch.key];
            } else {
              sheet.cells[patch.key] = {
                ...patch.cell,
                updatedBy: conn.collaborator.name,
                updatedAt: now,
              };
            }
          }
          currentWb.revision += 1;
          currentWb.updatedAt = now;

          broadcastSheetVisibleRoom(
            docId,
            currentWb,
            sheet,
            {
              type: 'cells:updated',
              clientId,
              sheetId: msg.sheetId,
              patches: msg.patches,
              revision: currentWb.revision,
              updatedAt: now,
              actorName: conn.collaborator.name,
              actorColor: conn.collaborator.color,
            },
            clientId
          );

          if (changedDiffs.length === 1) {
            const d = changedDiffs[0];
            const colTitle = sheet.colTypes?.[d.col]?.title?.trim();
            const addr = formatCellKeyAddr(d.key);
            const fromTxt = d.oldRaw === '' ? '(空)' : d.oldRaw.slice(0, 24);
            const toTxt = d.newRaw === '' ? '(清空)' : d.newRaw.slice(0, 24);
            const summary = `修改了 ${sheet.name} · ${addr}${colTitle ? ` (${colTitle})` : ''}`;
            recordActivity(docId, currentWb, conn, {
              type: 'cell_edit',
              sheetId: sheet.id,
              sheetName: sheet.name,
              cellKey: d.key,
              summary,
              detail: `${fromTxt} → ${toTxt}`,
            });
            maybeAutoSnapshot(docId, currentWb, conn, `${summary}（${fromTxt} → ${toTxt}）`, false);
          } else if (changedDiffs.length > 1) {
            const sampleAddrs = changedDiffs
              .slice(0, 3)
              .map((d) => formatCellKeyAddr(d.key))
              .join('、');
            const summary = `批量更新了 ${sheet.name} · ${changedDiffs.length} 个单元格`;
            const detail = `涉及 ${sampleAddrs}${changedDiffs.length > 3 ? ` 等 ${changedDiffs.length} 处` : ''}`;
            recordActivity(docId, currentWb, conn, {
              type: 'cell_batch',
              sheetId: sheet.id,
              sheetName: sheet.name,
              cellKey: changedDiffs[0].key,
              summary,
              detail,
            });
            maybeAutoSnapshot(docId, currentWb, conn, summary, changedDiffs.length >= 3);
          }
          schedulePersist();
          break;
        }
        case 'sheet:add': {
          if (!msg.sheet || currentWb.sheets.some((s) => s.id === msg.sheet.id)) break;
          ensureInitialBaselineVersion(docId, currentWb, conn);
          const newSheet: SheetData = msg.sheet;
          currentWb.sheets.push(newSheet);
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          broadcastRoom(
            docId,
            {
              type: 'sheet:added',
              clientId,
              sheet: newSheet,
              revision: currentWb.revision,
            },
            clientId
          );
          const addSummary = `新建了工作表「${newSheet.name}」`;
          recordActivity(docId, currentWb, conn, {
            type: 'sheet_op',
            sheetId: newSheet.id,
            sheetName: newSheet.name,
            summary: addSummary,
          });
          maybeAutoSnapshot(docId, currentWb, conn, addSummary, true);
          schedulePersist();
          break;
        }
        case 'sheet:rename': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          const cleanName = typeof msg.name === 'string' ? msg.name.trim().slice(0, 30) : '';
          if (!sheet || !cleanName) break;
          if (!canEditSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            rejectSheetEdit(sheet, '仅可编辑成员或所有者可重命名此工作表');
            break;
          }
          const oldName = sheet.name;
          if (oldName !== cleanName) {
            ensureInitialBaselineVersion(docId, currentWb, conn);
          }
          sheet.name = cleanName;
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          broadcastRoom(
            docId,
            {
              type: 'sheet:renamed',
              clientId,
              sheetId: msg.sheetId,
              name: cleanName,
              revision: currentWb.revision,
            },
            clientId
          );
          if (oldName !== cleanName) {
            const renSummary = `将工作表「${oldName}」重命名为「${cleanName}」`;
            recordActivity(docId, currentWb, conn, {
              type: 'sheet_op',
              sheetId: sheet.id,
              sheetName: cleanName,
              summary: renSummary,
            });
            maybeAutoSnapshot(docId, currentWb, conn, renSummary, false);
          }
          schedulePersist();
          break;
        }
        case 'sheet:delete': {
          if (currentWb.sheets.length <= 1) break;
          const idx = currentWb.sheets.findIndex((s) => s.id === msg.sheetId);
          if (idx === -1) break;
          const removed = currentWb.sheets[idx];
          if (!canEditSheet(resolveSheetRole(currentWb, removed, conn.collaborator.userId))) {
            rejectSheetEdit(removed, '仅可编辑成员或所有者可删除此工作表');
            break;
          }
          ensureInitialBaselineVersion(docId, currentWb, conn);
          currentWb.sheets.splice(idx, 1);
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          broadcastRoom(
            docId,
            {
              type: 'sheet:deleted',
              clientId,
              sheetId: msg.sheetId,
              revision: currentWb.revision,
            },
            clientId
          );
          const delSummary = `删除了工作表「${removed.name}」`;
          recordActivity(docId, currentWb, conn, {
            type: 'sheet_op',
            summary: delSummary,
          });
          maybeAutoSnapshot(docId, currentWb, conn, delSummary, true);
          schedulePersist();
          break;
        }
        case 'sheet:reorder': {
          if (!Array.isArray(msg.sheetIds) || msg.sheetIds.length === 0) break;
          const byId = new Map(currentWb.sheets.map((s) => [s.id, s]));
          const reordered: SheetData[] = [];
          const seen = new Set<string>();
          for (const id of msg.sheetIds) {
            const s = byId.get(id);
            if (s && !seen.has(id)) {
              reordered.push(s);
              seen.add(id);
            }
          }
          for (const s of currentWb.sheets) {
            if (!seen.has(s.id)) reordered.push(s);
          }
          const orderChanged = reordered.some((s, i) => s.id !== currentWb.sheets[i]?.id);
          if (!orderChanged) break;
          ensureInitialBaselineVersion(docId, currentWb, conn);
          currentWb.sheets = reordered;
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          broadcastRoom(
            docId,
            {
              type: 'sheet:reordered',
              clientId,
              sheetIds: reordered.map((s) => s.id),
              revision: currentWb.revision,
            },
            clientId
          );
          recordActivity(docId, currentWb, conn, {
            type: 'sheet_op',
            summary: '调整了工作表排列顺序',
          });
          schedulePersist();
          break;
        }
        case 'sheet:resize': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          if (!sheet) break;
          if (!canEditSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            rejectSheetEdit(sheet);
            break;
          }
          if (msg.colWidths) {
            sheet.colWidths = { ...sheet.colWidths, ...msg.colWidths };
          }
          if (msg.rowHeights) {
            sheet.rowHeights = { ...sheet.rowHeights, ...msg.rowHeights };
          }
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          schedulePersist();
          broadcastSheetVisibleRoom(
            docId,
            currentWb,
            sheet,
            {
              type: 'sheet:resized',
              clientId,
              sheetId: msg.sheetId,
              colWidths: msg.colWidths,
              rowHeights: msg.rowHeights,
              revision: currentWb.revision,
            },
            clientId
          );
          break;
        }
        case 'sheet:col_type': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          if (!sheet || typeof msg.col !== 'number' || !msg.schema) break;
          if (!canEditSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            rejectSheetEdit(sheet);
            break;
          }
          ensureInitialBaselineVersion(docId, currentWb, conn);
          if (!sheet.colTypes) sheet.colTypes = {};
          if (msg.schema.type === 'general' && !msg.schema.title?.trim()) {
            delete sheet.colTypes[msg.col];
          } else {
            sheet.colTypes[msg.col] = msg.schema;
          }
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          broadcastSheetVisibleRoom(
            docId,
            currentWb,
            sheet,
            {
              type: 'sheet:col_type_updated',
              clientId,
              sheetId: msg.sheetId,
              col: msg.col,
              schema: msg.schema,
              revision: currentWb.revision,
            },
            clientId
          );
          const colLabel = msg.schema.title?.trim()
            ? `「${msg.schema.title.trim()}」`
            : `第 ${colIdxToLetters(msg.col)} 列`;
          const colSummary = `调整了 ${sheet.name} ${colLabel}字段配置`;
          recordActivity(docId, currentWb, conn, {
            type: 'col_type',
            sheetId: sheet.id,
            sheetName: sheet.name,
            summary: colSummary,
          });
          maybeAutoSnapshot(docId, currentWb, conn, colSummary, false);
          schedulePersist();
          break;
        }
        case 'sheet:group_by': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          if (!sheet || !Array.isArray(msg.groupBy)) break;
          if (!canEditSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            rejectSheetEdit(sheet);
            break;
          }
          sheet.groupBy = msg.groupBy.slice(0, 3);
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          schedulePersist();
          broadcastSheetVisibleRoom(
            docId,
            currentWb,
            sheet,
            {
              type: 'sheet:group_by_updated',
              clientId,
              sheetId: msg.sheetId,
              groupBy: sheet.groupBy,
              revision: currentWb.revision,
            },
            clientId
          );
          recordActivity(docId, currentWb, conn, {
            type: 'group_by',
            sheetId: sheet.id,
            sheetName: sheet.name,
            summary:
              sheet.groupBy.length > 0
                ? `开启了 ${sheet.name} 的 ${sheet.groupBy.length} 级分组视图`
                : `清除了 ${sheet.name} 的分组视图`,
          });
          break;
        }
        case 'sheet:replace': {
          const existing = currentWb.sheets.find((s) => s.id === msg.sheet.id);
          if (existing && !canEditSheet(resolveSheetRole(currentWb, existing, conn.collaborator.userId))) {
            rejectSheetEdit(existing);
            break;
          }
          ensureInitialBaselineVersion(docId, currentWb, conn);
          const idx = currentWb.sheets.findIndex((s) => s.id === msg.sheet.id);
          // Preserve authoritative permission on sheet:replace
          const nextSheet: SheetData = existing?.permission
            ? { ...msg.sheet, permission: existing.permission }
            : msg.sheet;
          if (idx === -1) {
            currentWb.sheets.push(nextSheet);
          } else {
            currentWb.sheets[idx] = nextSheet;
          }
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          broadcastSheetVisibleRoom(
            docId,
            currentWb,
            nextSheet,
            {
              type: 'sheet:replaced',
              clientId,
              sheet: nextSheet,
              revision: currentWb.revision,
            },
            clientId
          );
          const repSummary = `更新了工作表「${nextSheet.name}」的数据或行列结构`;
          recordActivity(docId, currentWb, conn, {
            type: 'sheet_op',
            sheetId: nextSheet.id,
            sheetName: nextSheet.name,
            summary: repSummary,
          });
          maybeAutoSnapshot(docId, currentWb, conn, repSummary, true);
          schedulePersist();
          break;
        }
        case 'sheet:permission_update': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          if (!sheet || !msg.permission) break;
          if (currentWb.ownerId && currentWb.ownerId !== conn.collaborator.userId) {
            sendJson(ws, {
              type: 'permission:denied',
              sheetId: sheet.id,
              message: `仅工作表所有者（${currentWb.ownerName || '创建者'}）可修改数据权限`,
            });
            break;
          }
          if (!currentWb.ownerId) {
            currentWb.ownerId = conn.collaborator.userId;
            currentWb.ownerName = conn.collaborator.name;
          }

          const roomClients = rooms.get(docId);
          const prevRoles = new Map<string, ReturnType<typeof resolveSheetRole>>();
          if (roomClients) {
            for (const c of roomClients.values()) {
              prevRoles.set(c.clientId, resolveSheetRole(currentWb, sheet, c.collaborator.userId));
            }
          }

          const nextPerm: SheetPermission = {
            mode: msg.permission.mode,
            defaultRole: msg.permission.defaultRole || 'viewer',
            allowViewerExport: msg.permission.allowViewerExport !== false,
            members: Array.isArray(msg.permission.members)
              ? msg.permission.members.filter((m) => m.userId !== currentWb.ownerId).slice(0, 50)
              : [],
          };
          sheet.permission = nextPerm;
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          schedulePersist();

          if (roomClients) {
            for (const c of roomClients.values()) {
              const prevRole = prevRoles.get(c.clientId) || 'viewer';
              const nextRole = resolveSheetRole(currentWb, sheet, c.collaborator.userId);
              sendJson(c.ws, {
                type: 'sheet:permission_updated',
                clientId,
                sheetId: sheet.id,
                permission: nextPerm,
                revision: currentWb.revision,
              });
              if (prevRole === 'none' && nextRole !== 'none') {
                sendJson(c.ws, {
                  type: 'sheet:replaced',
                  clientId,
                  sheet,
                  revision: currentWb.revision,
                });
              } else if (prevRole !== 'none' && nextRole === 'none') {
                sendJson(c.ws, {
                  type: 'sheet:replaced',
                  clientId,
                  sheet: redactSheetForRestrictedUser(sheet),
                  revision: currentWb.revision,
                });
              }
            }
          }

          recordActivity(docId, currentWb, conn, {
            type: 'sheet_op',
            sheetId: sheet.id,
            sheetName: sheet.name,
            summary: `将「${sheet.name}」的数据权限设为「${getSheetPermissionLabel(nextPerm)}」`,
          });
          break;
        }
        case 'doc:rename': {
          const cleanTitle = typeof msg.title === 'string' ? msg.title.trim().slice(0, 60) : '';
          if (!cleanTitle) break;
          const oldTitle = currentWb.title;
          currentWb.title = cleanTitle;
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          schedulePersist();
          broadcastRoom(
            docId,
            {
              type: 'doc:renamed',
              clientId,
              title: cleanTitle,
              revision: currentWb.revision,
            },
            clientId
          );
          if (oldTitle !== cleanTitle) {
            recordActivity(docId, currentWb, conn, {
              type: 'doc_rename',
              summary: `将工作簿重命名为「${cleanTitle}」`,
              detail: `${oldTitle} → ${cleanTitle}`,
            });
          }
          break;
        }
        case 'version:create': {
          const hasAnyEdit = currentWb.sheets.some((s) =>
            canEditSheet(resolveSheetRole(currentWb, s, conn.collaborator.userId))
          );
          if (!hasAnyEdit) {
            sendJson(ws, {
              type: 'permission:denied',
              sheetId: currentWb.sheets[0]?.id || '',
              message: '您当前只有查看权限，无法创建版本快照',
            });
            break;
          }
          const cleanLabel =
            typeof msg.label === 'string' && msg.label.trim()
              ? msg.label.trim().slice(0, 40)
              : `版本快照 r${currentWb.revision}`;
          captureVersionSnapshot(docId, currentWb, {
            kind: 'manual',
            label: cleanLabel,
            summary: `手动保存版本快照「${cleanLabel}」`,
            actorName: conn.collaborator.name,
            actorColor: conn.collaborator.color,
            actorUserId: conn.collaborator.userId,
          });
          recordActivity(docId, currentWb, conn, {
            type: 'sheet_op',
            summary: `保存了手动版本「${cleanLabel}」`,
          });
          schedulePersist();
          break;
        }
        case 'version:restore': {
          const target = (currentWb.versions || []).find((v) => v.id === msg.versionId);
          if (!target || !Array.isArray(target.sheetSnapshots) || target.sheetSnapshots.length === 0) {
            break;
          }
          const isOwner = !currentWb.ownerId || currentWb.ownerId === conn.collaborator.userId;
          const canEditAllSheets = currentWb.sheets.every((s) =>
            canEditSheet(resolveSheetRole(currentWb, s, conn.collaborator.userId))
          );
          if (!isOwner && !canEditAllSheets) {
            sendJson(ws, {
              type: 'permission:denied',
              sheetId: currentWb.sheets[0]?.id || '',
              message: '仅工作簿所有者或具备全部工作表编辑权限的成员可恢复历史版本',
            });
            break;
          }

          // Backup current live state before overwriting
          captureVersionSnapshot(docId, currentWb, {
            kind: 'restore_backup',
            label: `恢复前备份 (r${currentWb.revision})`,
            summary: `恢复至 r${target.revision} 前自动保存的当前状态备份`,
            actorName: conn.collaborator.name,
            actorColor: conn.collaborator.color,
            actorUserId: conn.collaborator.userId,
          });

          const existingPermById = new Map<string, SheetPermission>();
          for (const s of currentWb.sheets) {
            if (s.permission) existingPermById.set(s.id, s.permission);
          }

          const restoredSheets: SheetData[] = structuredClone(target.sheetSnapshots).map((s) => {
            const currentPerm = existingPermById.get(s.id);
            return currentPerm ? { ...s, permission: currentPerm } : s;
          });

          currentWb.sheets = restoredSheets;
          if (target.workbookTitle) {
            currentWb.title = target.workbookTitle;
          }
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();

          const restoreSummary = `将工作簿恢复至历史版本 r${target.revision}${
            target.label ? `（${target.label}）` : ''
          }`;
          recordActivity(docId, currentWb, conn, {
            type: 'version_restore',
            summary: restoreSummary,
            detail: target.summary,
          });
          schedulePersist();

          const room = rooms.get(docId);
          if (room) {
            for (const c of room.values()) {
              sendJson(c.ws, {
                type: 'workbook:restored',
                workbook: sanitizeWorkbookForUser(currentWb, c.collaborator.userId),
                restoredVersionId: target.id,
                restoredRevision: target.revision,
                actorName: conn.collaborator.name,
              });
            }
          }
          break;
        }
        case 'user:rename': {
          const cleanName = typeof msg.name === 'string' ? msg.name.trim().slice(0, 24) : '';
          if (!cleanName) break;
          conn.collaborator.name = cleanName;
          if (currentWb.ownerId === conn.collaborator.userId) {
            currentWb.ownerName = cleanName;
            schedulePersist();
          }
          broadcastRoom(docId, {
            type: 'presence:update',
            collaborators: getCollaborators(docId),
          });
          break;
        }
        case 'comment:add': {
          const sheet = currentWb.sheets.find((s) => s.id === msg.sheetId);
          const cleanContent = typeof msg.content === 'string' ? msg.content.trim().slice(0, 500) : '';
          if (!sheet || !cleanContent || typeof msg.cellKey !== 'string') break;
          if (!canViewSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            sendJson(ws, { type: 'permission:denied', sheetId: sheet.id, message: '无权限评论此工作表' });
            break;
          }
          const comment: CellComment = {
            id: `cmt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
            sheetId: sheet.id,
            cellKey: msg.cellKey,
            authorId: conn.collaborator.userId,
            authorName: conn.collaborator.name,
            authorColor: conn.collaborator.color,
            content: cleanContent,
            mentions: Array.isArray(msg.mentions) ? msg.mentions.slice(0, 10) : undefined,
            createdAt: Date.now(),
            resolved: false,
          };
          if (!Array.isArray(currentWb.comments)) currentWb.comments = [];
          currentWb.comments.push(comment);
          currentWb.revision += 1;
          currentWb.updatedAt = comment.createdAt;
          schedulePersist();

          broadcastSheetVisibleRoom(docId, currentWb, sheet, {
            type: 'comment:added',
            clientId,
            comment,
            revision: currentWb.revision,
          });

          recordActivity(docId, currentWb, conn, {
            type: 'comment_add',
            sheetId: sheet.id,
            sheetName: sheet.name,
            cellKey: msg.cellKey,
            summary: `在 ${sheet.name} · ${formatCellKeyAddr(msg.cellKey)} 发表了批注`,
            detail: cleanContent.slice(0, 48),
          });
          break;
        }
        case 'comment:resolve': {
          if (!Array.isArray(currentWb.comments)) break;
          const comment = currentWb.comments.find((c) => c.id === msg.commentId);
          if (!comment) break;
          const sheet = currentWb.sheets.find((s) => s.id === comment.sheetId);
          if (sheet && !canViewSheet(resolveSheetRole(currentWb, sheet, conn.collaborator.userId))) {
            break;
          }
          comment.resolved = Boolean(msg.resolved);
          comment.resolvedBy = comment.resolved ? conn.collaborator.name : undefined;
          comment.resolvedAt = comment.resolved ? Date.now() : undefined;
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          schedulePersist();

          if (sheet) {
            broadcastSheetVisibleRoom(docId, currentWb, sheet, {
              type: 'comment:updated',
              clientId,
              comment,
              revision: currentWb.revision,
            });
          }

          recordActivity(docId, currentWb, conn, {
            type: 'comment_resolve',
            sheetId: comment.sheetId,
            sheetName: sheet?.name,
            cellKey: comment.cellKey,
            summary: `${comment.resolved ? '已解决' : '重新打开'} ${sheet?.name || ''} · ${formatCellKeyAddr(comment.cellKey)} 的批注`,
          });
          break;
        }
        case 'comment:delete': {
          if (!Array.isArray(currentWb.comments)) break;
          const idx = currentWb.comments.findIndex((c) => c.id === msg.commentId);
          if (idx === -1) break;
          const target = currentWb.comments[idx];
          const sheet = currentWb.sheets.find((s) => s.id === target.sheetId);
          const role = sheet ? resolveSheetRole(currentWb, sheet, conn.collaborator.userId) : 'viewer';
          if (target.authorId !== conn.collaborator.userId && !canEditSheet(role)) {
            break;
          }
          currentWb.comments.splice(idx, 1);
          currentWb.revision += 1;
          currentWb.updatedAt = Date.now();
          schedulePersist();

          if (sheet) {
            broadcastSheetVisibleRoom(docId, currentWb, sheet, {
              type: 'comment:deleted',
              clientId,
              commentId: msg.commentId,
              revision: currentWb.revision,
            });
          } else {
            broadcastRoom(docId, {
              type: 'comment:deleted',
              clientId,
              commentId: msg.commentId,
              revision: currentWb.revision,
            });
          }
          break;
        }
      }
    });

    ws.on('close', () => {
      room.delete(clientId);
      if (room.size === 0) {
        rooms.delete(docId);
      } else {
        broadcastRoom(docId, {
          type: 'presence:update',
          collaborators: getCollaborators(docId),
        });
      }
    });
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR === 'true' ? false : { server },
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.join(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  server.listen(PORT, '0.0.0.0', () => {
    console.log(`Collaborative Excel server running on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Server failed to start:', err);
  process.exit(1);
});
