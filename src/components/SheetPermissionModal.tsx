import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  Crown,
  Edit3,
  Eye,
  EyeOff,
  Lock,
  Shield,
  ShieldAlert,
  Trash2,
  UserPlus,
  X,
} from 'lucide-react';
import type {
  Collaborator,
  SheetAccessMode,
  SheetData,
  SheetMemberPermission,
  SheetPermission,
  SheetRole,
} from '../types/spreadsheet';
import {
  DEFAULT_SHEET_PERMISSION,
  getSheetPermissionLabel,
  resolveSheetRole,
} from '../engine/permissions';

interface SheetPermissionModalProps {
  open: boolean;
  sheets: SheetData[];
  initialSheetId: string;
  ownerId?: string;
  ownerName?: string;
  selfUserId: string;
  collaborators: Collaborator[];
  onSavePermission: (sheetId: string, permission: SheetPermission) => void;
  onClose: () => void;
}

const ROLE_OPTIONS: { value: SheetRole; label: string; desc: string }[] = [
  { value: 'editor', label: '可编辑', desc: '可修改单元格、字段配置与行列结构' },
  { value: 'viewer', label: '仅查看', desc: '只读浏览数据与发表批注，不可修改内容' },
  { value: 'none', label: '不可见', desc: '完全禁止访问并隐藏该工作表数据' },
];

export const SheetPermissionModal: React.FC<SheetPermissionModalProps> = ({
  open,
  sheets,
  initialSheetId,
  ownerId,
  ownerName,
  selfUserId,
  collaborators,
  onSavePermission,
  onClose,
}) => {
  const [selectedSheetId, setSelectedSheetId] = useState(initialSheetId);
  const [draft, setDraft] = useState<SheetPermission>(DEFAULT_SHEET_PERMISSION);
  const [customMemberId, setCustomMemberId] = useState('');
  const [customMemberName, setCustomMemberName] = useState('');

  useEffect(() => {
    if (open) {
      setSelectedSheetId(initialSheetId);
    }
  }, [open, initialSheetId]);

  const targetSheet = useMemo(
    () => sheets.find((s) => s.id === selectedSheetId) || sheets[0] || null,
    [sheets, selectedSheetId]
  );

  useEffect(() => {
    if (!open || !targetSheet) return;
    const perm = targetSheet.permission || DEFAULT_SHEET_PERMISSION;
    setDraft({
      mode: perm.mode,
      defaultRole: perm.defaultRole || 'viewer',
      allowViewerExport: perm.allowViewerExport !== false,
      members: [...(perm.members || [])],
    });
  }, [open, targetSheet]);

  const isOwner = !ownerId || ownerId === selfUserId;

  // Merge currently online collaborators + already configured members (excluding owner)
  const knownUsers = useMemo(() => {
    const map = new Map<string, { userId: string; name: string; color?: string; online: boolean }>();
    for (const c of collaborators) {
      if (ownerId && c.userId === ownerId) continue;
      if (!map.has(c.userId)) {
        map.set(c.userId, {
          userId: c.userId,
          name: c.name,
          color: c.color,
          online: true,
        });
      }
    }
    for (const m of draft.members) {
      if (ownerId && m.userId === ownerId) continue;
      if (!map.has(m.userId)) {
        map.set(m.userId, {
          userId: m.userId,
          name: m.name,
          online: false,
        });
      }
    }
    return Array.from(map.values());
  }, [collaborators, draft.members, ownerId]);

  if (!open || !targetSheet) return null;

  const selfRole = resolveSheetRole({ ownerId }, targetSheet, selfUserId);

  const setMemberRole = (userId: string, name: string, role: SheetRole) => {
    setDraft((prev) => {
      const exists = prev.members.some((m) => m.userId === userId);
      const nextMembers: SheetMemberPermission[] = exists
        ? prev.members.map((m) => (m.userId === userId ? { ...m, name, role } : m))
        : [...prev.members, { userId, name, role }];
      return { ...prev, members: nextMembers };
    });
  };

  const removeMemberOverride = (userId: string) => {
    setDraft((prev) => ({
      ...prev,
      members: prev.members.filter((m) => m.userId !== userId),
    }));
  };

  const handleAddCustomMember = (e: React.FormEvent) => {
    e.preventDefault();
    const uid = customMemberId.trim();
    const uname = customMemberName.trim() || uid;
    if (!uid || uid === ownerId) return;
    setMemberRole(uid, uname, 'viewer');
    setCustomMemberId('');
    setCustomMemberName('');
  };

  const handleSave = () => {
    if (!isOwner) {
      onClose();
      return;
    }
    onSavePermission(targetSheet.id, draft);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <div className="fixed inset-0 bg-slate-900/35" onClick={onClose} />
      <div className="relative w-full max-w-xl bg-white border border-slate-200 rounded-xl shadow-2xl overflow-hidden flex flex-col max-h-[88vh] z-10">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2 min-w-0">
            <Shield className="w-4 h-4 text-emerald-700 shrink-0" />
            <h2 className="text-sm font-semibold text-slate-900 truncate">
              工作表数据权限设置
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            data-tip="关闭权限设置"
            className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Sheet Selector + Owner Metadata */}
        <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <label className="text-xs font-medium text-slate-600 whitespace-nowrap">
              目标工作表
            </label>
            <select
              value={targetSheet.id}
              onChange={(e) => setSelectedSheetId(e.target.value)}
              className="h-7 px-2.5 text-xs font-medium bg-white border border-slate-300 rounded text-slate-900 outline-none focus:border-emerald-600 cursor-pointer"
            >
              {sheets.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.name}（{getSheetPermissionLabel(s.permission)}）
                </option>
              ))}
            </select>
          </div>

          <div className="flex items-center gap-1.5 text-xs text-slate-600">
            <Crown className="w-3.5 h-3.5 text-amber-600 shrink-0" />
            <span>所有者：</span>
            <span className="font-medium text-slate-900">{ownerName || '创建者'}</span>
            {isOwner && <span className="text-emerald-700 font-medium">(我)</span>}
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto px-5 py-4 space-y-5">
          {!isOwner && (
            <div className="px-3.5 py-2.5 rounded-lg bg-amber-50 border border-amber-200 flex items-start gap-2 text-xs text-amber-900">
              <ShieldAlert className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
              <div>
                <div className="font-medium">
                  当前您的权限：{selfRole === 'editor' ? '可编辑成员' : selfRole === 'viewer' ? '仅查看成员' : '无权查看'}
                </div>
                <div className="text-amber-800/90 mt-0.5">
                  仅工作表所有者「{ownerName || '创建者'}」可修改数据权限配置。
                </div>
              </div>
            </div>
          )}

          {/* Access Mode Cards */}
          <div>
            <div className="text-xs font-semibold text-slate-800 mb-2">工作表访问范围</div>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
              {(
                [
                  {
                    mode: 'all_edit' as SheetAccessMode,
                    title: '全员可编辑',
                    desc: '所有加入协作者均可查看和编辑此表',
                    icon: Edit3,
                  },
                  {
                    mode: 'read_only' as SheetAccessMode,
                    title: '全员只读',
                    desc: '仅所有者可编辑，其余成员仅可查看',
                    icon: Lock,
                  },
                  {
                    mode: 'custom' as SheetAccessMode,
                    title: '指定成员权限',
                    desc: '按成员精细分配编辑、查看或禁止访问',
                    icon: Shield,
                  },
                ]
              ).map((item) => {
                const Icon = item.icon;
                const active = draft.mode === item.mode;
                return (
                  <button
                    key={item.mode}
                    type="button"
                    disabled={!isOwner}
                    onClick={() =>
                      setDraft((prev) => ({
                        ...prev,
                        mode: item.mode,
                        defaultRole:
                          item.mode === 'all_edit'
                            ? 'editor'
                            : item.mode === 'read_only'
                            ? 'viewer'
                            : prev.defaultRole,
                      }))
                    }
                    className={`text-left p-3 rounded-lg border transition-colors ${
                      active
                        ? 'border-emerald-600 bg-emerald-50/70'
                        : 'border-slate-200 bg-white hover:border-slate-300'
                    } ${!isOwner ? 'opacity-75 cursor-not-allowed' : 'cursor-pointer'}`}
                  >
                    <div className="flex items-center justify-between gap-1.5 mb-1">
                      <span className="flex items-center gap-1.5 text-xs font-semibold text-slate-900">
                        <Icon
                          className={`w-3.5 h-3.5 ${
                            active ? 'text-emerald-700' : 'text-slate-500'
                          }`}
                        />
                        {item.title}
                      </span>
                      {active && <Check className="w-3.5 h-3.5 text-emerald-700 shrink-0" />}
                    </div>
                    <p className="text-[11px] text-slate-500 leading-relaxed">{item.desc}</p>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Custom Member Rules */}
          {draft.mode === 'custom' && (
            <div className="space-y-4">
              <div className="flex items-center justify-between gap-3 p-3 rounded-lg bg-slate-50 border border-slate-200">
                <div>
                  <div className="text-xs font-semibold text-slate-800">未单独指定成员的默认权限</div>
                  <div className="text-[11px] text-slate-500 mt-0.5">
                    新加入链接的成员将自动适用此默认权限
                  </div>
                </div>
                <select
                  disabled={!isOwner}
                  value={draft.defaultRole}
                  onChange={(e) =>
                    setDraft((prev) => ({ ...prev, defaultRole: e.target.value as SheetRole }))
                  }
                  className="h-7 px-2.5 text-xs font-medium bg-white border border-slate-300 rounded text-slate-800 outline-none focus:border-emerald-600 disabled:opacity-60 cursor-pointer"
                >
                  {ROLE_OPTIONS.map((opt) => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <div className="flex items-center justify-between mb-2">
                  <span className="text-xs font-semibold text-slate-800">成员权限列表</span>
                  <span className="text-[11px] text-slate-400">
                    默认继承：{ROLE_OPTIONS.find((r) => r.value === draft.defaultRole)?.label}
                  </span>
                </div>

                <div className="border border-slate-200 rounded-lg divide-y divide-slate-100 overflow-hidden">
                  {/* Owner Row */}
                  <div className="px-3.5 py-2.5 flex items-center justify-between gap-2 bg-slate-50/70">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="w-6 h-6 rounded-full bg-emerald-700 text-white text-xs font-semibold flex items-center justify-center shrink-0">
                        {(ownerName || '创').slice(0, 1)}
                      </span>
                      <div className="min-w-0">
                        <div className="text-xs font-medium text-slate-900 truncate">
                          {ownerName || '工作表创建者'}
                        </div>
                        <div className="text-[11px] text-slate-500">工作表所有者（最高权限）</div>
                      </div>
                    </div>
                    <span className="text-xs font-medium text-emerald-700 shrink-0">可管理与编辑</span>
                  </div>

                  {knownUsers.length === 0 ? (
                    <div className="px-4 py-5 text-center text-xs text-slate-400">
                      当前暂无其他协作者在线。您可在下方输入成员 ID 预先配置，或邀请其他成员加入房间。
                    </div>
                  ) : (
                    knownUsers.map((u) => {
                      const override = draft.members.find((m) => m.userId === u.userId);
                      const effectiveRole = override ? override.role : draft.defaultRole;
                      return (
                        <div
                          key={u.userId}
                          className="px-3.5 py-2.5 flex items-center justify-between gap-2"
                        >
                          <div className="flex items-center gap-2 min-w-0">
                            <span
                              style={{ backgroundColor: u.color || '#64748b' }}
                              className="w-6 h-6 rounded-full text-white text-xs font-semibold flex items-center justify-center shrink-0"
                            >
                              {u.name.slice(0, 1)}
                            </span>
                            <div className="min-w-0">
                              <div className="text-xs font-medium text-slate-900 truncate flex items-center gap-1.5">
                                <span>{u.name}</span>
                                {u.online && (
                                  <span className="text-[10px] text-emerald-700 font-normal">
                                    · 在线
                                  </span>
                                )}
                              </div>
                              <div className="text-[11px] text-slate-400 font-mono-tabular truncate">
                                {u.userId}
                              </div>
                            </div>
                          </div>

                          <div className="flex items-center gap-1.5 shrink-0">
                            <select
                              disabled={!isOwner}
                              value={effectiveRole}
                              onChange={(e) =>
                                setMemberRole(u.userId, u.name, e.target.value as SheetRole)
                              }
                              className="h-7 px-2 text-xs bg-white border border-slate-300 rounded text-slate-800 outline-none focus:border-emerald-600 disabled:opacity-60 cursor-pointer"
                            >
                              <option value="editor">可编辑</option>
                              <option value="viewer">仅查看</option>
                              <option value="none">不可见</option>
                            </select>
                            {override && isOwner && (
                              <button
                                type="button"
                                onClick={() => removeMemberOverride(u.userId)}
                                data-tip="恢复默认权限"
                                className="p-1 text-slate-400 hover:text-red-600 rounded cursor-pointer"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>

                {isOwner && (
                  <form onSubmit={handleAddCustomMember} className="mt-2.5 flex items-center gap-2">
                    <input
                      type="text"
                      value={customMemberId}
                      onChange={(e) => setCustomMemberId(e.target.value)}
                      placeholder="成员 ID（如 u-xxx）"
                      className="flex-1 h-7 px-2.5 text-xs border border-slate-200 rounded focus:border-emerald-600 outline-none font-mono-tabular"
                    />
                    <input
                      type="text"
                      value={customMemberName}
                      onChange={(e) => setCustomMemberName(e.target.value)}
                      placeholder="备注名称（可选）"
                      className="w-32 h-7 px-2.5 text-xs border border-slate-200 rounded focus:border-emerald-600 outline-none"
                    />
                    <button
                      type="submit"
                      aria-disabled={!customMemberId.trim()}
                      onClick={(e) => {
                        if (!customMemberId.trim()) e.preventDefault();
                      }}
                      data-tip={!customMemberId.trim() ? '请先输入成员 ID 后添加' : '将此成员加入自定义权限列表'}
                      className={`h-7 px-2.5 text-xs font-medium text-emerald-700 bg-emerald-50 rounded flex items-center gap-1 shrink-0 ${
                        !customMemberId.trim() ? 'opacity-40 cursor-not-allowed' : 'hover:bg-emerald-100 cursor-pointer'
                      }`}
                    >
                      <UserPlus className="w-3.5 h-3.5" />
                      <span>添加成员</span>
                    </button>
                  </form>
                )}
              </div>
            </div>
          )}

          {/* Viewer Export / Copy Toggle */}
          {draft.mode !== 'all_edit' && (
            <label className="flex items-start gap-2.5 p-3 rounded-lg border border-slate-200 bg-slate-50/60 cursor-pointer">
              <input
                type="checkbox"
                disabled={!isOwner}
                checked={draft.allowViewerExport !== false}
                onChange={(e) =>
                  setDraft((prev) => ({ ...prev, allowViewerExport: e.target.checked }))
                }
                className="mt-0.5 w-3.5 h-3.5 accent-emerald-700 rounded cursor-pointer"
              />
              <div>
                <div className="text-xs font-medium text-slate-900">
                  允许「仅查看」成员复制与导出此工作表数据
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">
                  取消勾选后，只读成员将无法导出 CSV/XLSX 或复制该表内容，适合敏感财务数据保护
                </div>
              </div>
            </label>
          )}

          {/* Role legend */}
          <div className="pt-1 border-t border-slate-100 flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] text-slate-500">
            <span className="inline-flex items-center gap-1">
              <Edit3 className="w-3 h-3 text-emerald-700" /> 可编辑：完整读写
            </span>
            <span className="inline-flex items-center gap-1">
              <Eye className="w-3 h-3 text-amber-600" /> 仅查看：禁止修改内容
            </span>
            <span className="inline-flex items-center gap-1">
              <EyeOff className="w-3 h-3 text-red-600" /> 不可见：服务端屏蔽下发
            </span>
          </div>
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="h-8 px-3 text-xs font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-200/70 rounded-md transition-colors cursor-pointer"
          >
            {isOwner ? '取消' : '关闭'}
          </button>
          {isOwner && (
            <button
              type="button"
              onClick={handleSave}
              className="h-8 px-4 text-xs font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded-md transition-colors cursor-pointer"
            >
              保存并实时生效
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
