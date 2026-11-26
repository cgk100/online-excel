import type {
  SheetData,
  SheetPermission,
  SheetRole,
  WorkbookData,
} from '../types/spreadsheet';

export const DEFAULT_SHEET_PERMISSION: SheetPermission = {
  mode: 'all_edit',
  defaultRole: 'editor',
  allowViewerExport: true,
  members: [],
};

export function resolveSheetRole(
  workbook: Pick<WorkbookData, 'ownerId'> | null | undefined,
  sheet: Pick<SheetData, 'permission'> | null | undefined,
  userId: string
): 'owner' | SheetRole {
  if (!workbook || !sheet) return 'viewer';
  if (workbook.ownerId && workbook.ownerId === userId) {
    return 'owner';
  }
  const perm = sheet.permission;
  if (!perm || perm.mode === 'all_edit') {
    return 'editor';
  }
  if (perm.mode === 'read_only') {
    return 'viewer';
  }
  const matched = perm.members?.find((m) => m.userId === userId);
  if (matched) {
    return matched.role;
  }
  return perm.defaultRole || 'viewer';
}

export function canEditSheet(role: 'owner' | SheetRole): boolean {
  return role === 'owner' || role === 'editor';
}

export function canViewSheet(role: 'owner' | SheetRole): boolean {
  return role !== 'none';
}

export function canExportSheet(
  sheet: Pick<SheetData, 'permission'> | null | undefined,
  role: 'owner' | SheetRole
): boolean {
  if (role === 'owner' || role === 'editor') return true;
  if (role === 'none') return false;
  return sheet?.permission?.allowViewerExport !== false;
}

export function redactSheetForRestrictedUser(sheet: SheetData): SheetData {
  return {
    ...sheet,
    colTypes: undefined,
    groupBy: undefined,
    cells: {},
  };
}

export function getSheetPermissionLabel(permission?: SheetPermission): string {
  if (!permission || permission.mode === 'all_edit') return '全员可编辑';
  if (permission.mode === 'read_only') return '全员只读';
  return '指定权限';
}
