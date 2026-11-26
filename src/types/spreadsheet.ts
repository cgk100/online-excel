export type HorizontalAlign = 'left' | 'center' | 'right';
export type VerticalAlign = 'top' | 'middle' | 'bottom';
export type NumberFormatType =
  | 'general'
  | 'number'
  | 'currency_cny'
  | 'currency_usd'
  | 'currency_eur'
  | 'percent'
  | 'progress'
  | 'date'
  | 'boolean'
  | 'text';

export type ColumnDataType =
  | 'general'
  | 'text'
  | 'select'
  | 'multi_select'
  | 'person'
  | 'date'
  | 'number'
  | 'percent'
  | 'boolean'
  | 'url'
  | 'formula'
  | 'auto_number'
  | 'phone'
  | 'email'
  | 'location'
  | 'barcode'
  | 'progress'
  | 'image'
  | 'currency_cny'
  | 'currency_usd'
  | 'currency_eur';

export interface ColumnSchema {
  type: ColumnDataType;
  title?: string;
  options?: string[];
  currencyCode?: 'CNY' | 'USD' | 'EUR';
  decimals?: number;
  autoPrefix?: string;
  autoDigits?: number;
}

export interface GroupRule {
  col: number;
  order: 'asc' | 'desc';
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  bgColor?: string;
  align?: HorizontalAlign;
  vAlign?: VerticalAlign;
  fontSize?: number;
  wrapText?: boolean;
  numberFormat?: NumberFormatType;
  decimals?: number;
  borderAll?: boolean;
}

export interface CellImage {
  url: string;
  name: string;
  mimeType?: string;
  size?: number;
}

export interface CellData {
  /** Raw input: literal value or formula starting with '=' */
  raw: string;
  style?: CellStyle;
  image?: CellImage;
  /** Last editor metadata */
  updatedBy?: string;
  updatedAt?: number;
}

export type SheetRole = 'editor' | 'viewer' | 'none';
export type SheetAccessMode = 'all_edit' | 'read_only' | 'custom';

export interface SheetMemberPermission {
  userId: string;
  name: string;
  role: SheetRole;
}

export interface SheetPermission {
  mode: SheetAccessMode;
  defaultRole: SheetRole;
  allowViewerExport?: boolean;
  members: SheetMemberPermission[];
}

export interface SheetData {
  id: string;
  name: string;
  rowCount: number;
  colCount: number;
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  colTypes?: Record<number, ColumnSchema>;
  groupBy?: GroupRule[];
  permission?: SheetPermission;
  frozenRows: number;
  frozenCols: number;
  /** Map of "row,col" -> CellData */
  cells: Record<string, CellData>;
}

export interface CellComment {
  id: string;
  sheetId: string;
  cellKey: string;
  authorId: string;
  authorName: string;
  authorColor: string;
  content: string;
  mentions?: string[];
  createdAt: number;
  resolved?: boolean;
  resolvedBy?: string;
  resolvedAt?: number;
}

export type ActivityActionType =
  | 'cell_edit'
  | 'cell_batch'
  | 'comment_add'
  | 'comment_resolve'
  | 'col_type'
  | 'group_by'
  | 'sheet_op'
  | 'doc_rename'
  | 'version_restore';

export interface ActivityEntry {
  id: string;
  type: ActivityActionType;
  actorName: string;
  actorColor: string;
  sheetId?: string;
  sheetName?: string;
  cellKey?: string;
  summary: string;
  detail?: string;
  createdAt: number;
}

export type WorkbookVersionKind = 'initial' | 'auto' | 'manual' | 'restore_backup';

export interface WorkbookVersionSheetStat {
  id: string;
  name: string;
  nonEmptyCells: number;
}

export interface WorkbookVersion {
  id: string;
  revision: number;
  kind: WorkbookVersionKind;
  label?: string;
  summary: string;
  actorName: string;
  actorColor: string;
  actorUserId?: string;
  createdAt: number;
  workbookTitle: string;
  sheetStats: WorkbookVersionSheetStat[];
  sheetSnapshots?: SheetData[];
}

export interface WorkbookData {
  id: string;
  title: string;
  ownerId?: string;
  ownerName?: string;
  revision: number;
  updatedAt: number;
  sheets: SheetData[];
  comments?: CellComment[];
  activities?: ActivityEntry[];
  versions?: WorkbookVersion[];
}

export interface CellCoord {
  row: number;
  col: number;
}

export interface SelectionRange {
  start: CellCoord;
  end: CellCoord;
}

export interface Collaborator {
  clientId: string;
  userId: string;
  name: string;
  color: string;
  sheetId: string;
  selection: SelectionRange | null;
  editingCell: CellCoord | null;
  editingValue?: string;
  lastActiveAt: number;
}

export interface CellPatch {
  key: string; // "row,col"
  cell: CellData | null; // null deletes cell
}

export interface WorkbookSummary {
  id: string;
  title: string;
  updatedAt: number;
  sheetCount: number;
  activeUsers: number;
}

export type WsClientMessage =
  | {
      type: 'cursor:move';
      sheetId: string;
      selection: SelectionRange | null;
    }
  | {
      type: 'cell:editing';
      sheetId: string;
      cell: CellCoord | null;
      value?: string;
    }
  | {
      type: 'cells:update';
      sheetId: string;
      patches: CellPatch[];
    }
  | {
      type: 'sheet:add';
      sheet: SheetData;
    }
  | {
      type: 'sheet:rename';
      sheetId: string;
      name: string;
    }
  | {
      type: 'sheet:delete';
      sheetId: string;
    }
  | {
      type: 'sheet:reorder';
      sheetIds: string[];
    }
  | {
      type: 'sheet:resize';
      sheetId: string;
      colWidths?: Record<number, number>;
      rowHeights?: Record<number, number>;
    }
  | {
      type: 'sheet:col_type';
      sheetId: string;
      col: number;
      schema: ColumnSchema;
    }
  | {
      type: 'sheet:group_by';
      sheetId: string;
      groupBy: GroupRule[];
    }
  | {
      type: 'sheet:replace';
      sheet: SheetData;
    }
  | {
      type: 'doc:rename';
      title: string;
    }
  | {
      type: 'user:rename';
      name: string;
    }
  | {
      type: 'comment:add';
      sheetId: string;
      cellKey: string;
      content: string;
      mentions?: string[];
    }
  | {
      type: 'comment:resolve';
      commentId: string;
      resolved: boolean;
    }
  | {
      type: 'comment:delete';
      commentId: string;
    }
  | {
      type: 'sheet:permission_update';
      sheetId: string;
      permission: SheetPermission;
    }
  | {
      type: 'version:create';
      label?: string;
    }
  | {
      type: 'version:restore';
      versionId: string;
    }
  | {
      type: 'sync:request';
    };

export type WsServerMessage =
  | {
      type: 'init';
      workbook: WorkbookData;
      collaborators: Collaborator[];
      selfClientId: string;
    }
  | {
      type: 'presence:update';
      collaborators: Collaborator[];
    }
  | {
      type: 'cursor:moved';
      clientId: string;
      sheetId: string;
      selection: SelectionRange | null;
    }
  | {
      type: 'cell:editing';
      clientId: string;
      sheetId: string;
      cell: CellCoord | null;
      value?: string;
    }
  | {
      type: 'cells:updated';
      clientId: string;
      sheetId: string;
      patches: CellPatch[];
      revision: number;
      updatedAt: number;
      actorName?: string;
      actorColor?: string;
    }
  | {
      type: 'sheet:added';
      clientId: string;
      sheet: SheetData;
      revision: number;
    }
  | {
      type: 'sheet:renamed';
      clientId: string;
      sheetId: string;
      name: string;
      revision: number;
    }
  | {
      type: 'sheet:deleted';
      clientId: string;
      sheetId: string;
      revision: number;
    }
  | {
      type: 'sheet:reordered';
      clientId: string;
      sheetIds: string[];
      revision: number;
    }
  | {
      type: 'sheet:resized';
      clientId: string;
      sheetId: string;
      colWidths?: Record<number, number>;
      rowHeights?: Record<number, number>;
      revision: number;
    }
  | {
      type: 'sheet:col_type_updated';
      clientId: string;
      sheetId: string;
      col: number;
      schema: ColumnSchema;
      revision: number;
    }
  | {
      type: 'sheet:group_by_updated';
      clientId: string;
      sheetId: string;
      groupBy: GroupRule[];
      revision: number;
    }
  | {
      type: 'sheet:replaced';
      clientId: string;
      sheet: SheetData;
      revision: number;
    }
  | {
      type: 'doc:renamed';
      clientId: string;
      title: string;
      revision: number;
    }
  | {
      type: 'comment:added';
      clientId: string;
      comment: CellComment;
      revision: number;
    }
  | {
      type: 'comment:updated';
      clientId: string;
      comment: CellComment;
      revision: number;
    }
  | {
      type: 'comment:deleted';
      clientId: string;
      commentId: string;
      revision: number;
    }
  | {
      type: 'sheet:permission_updated';
      clientId: string;
      sheetId: string;
      permission: SheetPermission;
      revision: number;
    }
  | {
      type: 'permission:denied';
      sheetId: string;
      message: string;
    }
  | {
      type: 'activity:logged';
      entry: ActivityEntry;
    }
  | {
      type: 'version:added';
      version: WorkbookVersion;
    }
  | {
      type: 'workbook:restored';
      workbook: WorkbookData;
      restoredVersionId: string;
      restoredRevision: number;
      actorName: string;
    };

export interface AuthUser {
  id: string;
  name: string;
  username?: string;
  role: 'account' | 'alipay';
}

export interface AuthSession {
  token: string;
  user: AuthUser;
}

