import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  Clock,
  Copy,
  Crosshair,
  Download,
  ExternalLink,
  Eye,
  EyeOff,
  FolderOpen,
  History,
  LogOut,
  Menu,
  Pencil,
  Share2,
  Shield,
  Table2,
  Upload,
  Users,
  WifiOff,
} from 'lucide-react';
import type { Collaborator, SheetData } from '../types/spreadsheet';
import type { ConnectionState } from '../hooks/useCollaborativeWorkbook';
import type { CollabDrawerTab } from './CollabActivityDrawer';
import { colIndexToLetter } from '../engine/formula';

interface TopHeaderProps {
  docId: string;
  title: string;
  sheets: SheetData[];
  collaborators: Collaborator[];
  selfClientId: string;
  connectionState: ConnectionState;
  userName: string;
  followingClientId: string | null;
  unreadActivityCount: number;
  openCommentCount: number;
  canExportActiveSheet?: boolean;
  activePermissionLabel?: string;
  isActivePermissionRestricted?: boolean;
  workbooksOpen?: boolean;
  onRenameWorkbook: (title: string) => void;
  onRenameSelf: (name: string) => void;
  onOpenWorkbooks: () => void;
  onJumpToCollaborator: (collab: Collaborator) => void;
  onToggleFollowCollaborator: (clientId: string) => void;
  onOpenActivityDrawer: (tab?: CollabDrawerTab) => void;
  onOpenPermissions: () => void;
  onExportXlsx: () => void;
  onExportCsv: () => void;
  onImportFile: (file: File) => void;
  onLogout: () => void;
}

export const TopHeader: React.FC<TopHeaderProps> = ({
  docId,
  title,
  sheets,
  collaborators,
  selfClientId,
  connectionState,
  userName,
  followingClientId,
  unreadActivityCount,
  openCommentCount,
  canExportActiveSheet = true,
  activePermissionLabel,
  isActivePermissionRestricted = false,
  workbooksOpen = false,
  onRenameWorkbook,
  onRenameSelf,
  onOpenWorkbooks,
  onJumpToCollaborator,
  onToggleFollowCollaborator,
  onOpenActivityDrawer,
  onOpenPermissions,
  onExportXlsx,
  onExportCsv,
  onImportFile,
  onLogout,
}) => {
  const [editingTitle, setEditingTitle] = useState(false);
  const [draftTitle, setDraftTitle] = useState(title);
  const [shareOpen, setShareOpen] = useState(false);
  const [guestSeed, setGuestSeed] = useState(() => Math.random().toString(36).slice(2, 6));
  const [exportOpen, setExportOpen] = useState(false);
  const [membersOpen, setMembersOpen] = useState(false);
  const [editingName, setEditingName] = useState(false);
  const [draftName, setDraftName] = useState(userName);
  const [copied, setCopied] = useState(false);

  const shareRef = useRef<HTMLDivElement>(null);
  const exportRef = useRef<HTMLDivElement>(null);
  const membersRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const sheetNameMap = useMemo(() => {
    const m = new Map<string, string>();
    for (const s of sheets) m.set(s.id, s.name);
    return m;
  }, [sheets]);

  useEffect(() => {
    setDraftTitle(title);
  }, [title]);

  useEffect(() => {
    setDraftName(userName);
  }, [userName]);

  useEffect(() => {
    function handleOutside(e: MouseEvent) {
      if (shareRef.current && !shareRef.current.contains(e.target as Node)) {
        setShareOpen(false);
      }
      if (exportRef.current && !exportRef.current.contains(e.target as Node)) {
        setExportOpen(false);
      }
      if (membersRef.current && !membersRef.current.contains(e.target as Node)) {
        setMembersOpen(false);
      }
    }
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, []);

  const shareUrl = `${window.location.origin}${window.location.pathname}?doc=${encodeURIComponent(docId)}`;
  const guestTestUrl = `${shareUrl}&as=m-${guestSeed}`;

  const handleCopyShareUrl = async () => {
    try {
      await navigator.clipboard.writeText(shareUrl);
      setCopied(true);
      setTimeout(() => setCopied(false), 1800);
    } catch {
      setCopied(false);
    }
  };

  const otherCollaborators = collaborators.filter((c) => c.clientId !== selfClientId);
  const selfCollab = collaborators.find((c) => c.clientId === selfClientId);
  const followedCollab = followingClientId
    ? otherCollaborators.find((c) => c.clientId === followingClientId)
    : undefined;

  const formatCollabLocation = (c: Collaborator) => {
    const sName = sheetNameMap.get(c.sheetId) || '工作表';
    if (!c.selection) return sName;
    const addr = `${colIndexToLetter(c.selection.start.col)}${c.selection.start.row + 1}`;
    return c.editingCell ? `${sName} · 正在编辑 ${addr}` : `${sName} · ${addr}`;
  };

  return (
    <header className="h-12 bg-[#007A55] text-white border-b border-[#006045] px-3 flex items-center justify-between gap-4 select-none shrink-0 z-30">
      {/* Left Zone: Brand + Workbook Switcher + Editable Title */}
      <div className="flex items-center gap-2 min-w-0">
        <button
          type="button"
          onClick={onOpenWorkbooks}
          data-tip={workbooksOpen ? '收起左侧工作簿列表' : '点击切换或新建协同表格'}
          className={`flex items-center gap-2 px-2 py-1.5 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
            workbooksOpen ? 'bg-white/20 text-white' : 'text-white hover:bg-white/15'
          }`}
        >
          <Menu className="w-4 h-4 text-white/90 shrink-0" />
          <span className="w-6 h-6 rounded bg-white/15 border border-white/20 text-white flex items-center justify-center shrink-0">
            <Table2 className="w-3.5 h-3.5" />
          </span>
          <span className="text-sm font-semibold tracking-tight">元启表格</span>
        </button>

        <span className="text-white/35 select-none">/</span>

        <button
          type="button"
          onClick={onOpenWorkbooks}
          data-tip={workbooksOpen ? '收起左侧工作簿列表' : '在左侧展开工作簿列表'}
          className={`flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
            workbooksOpen
              ? 'bg-white/20 text-white border-white/30'
              : 'text-white/90 border-transparent hover:text-white hover:bg-white/15'
          }`}
        >
          <FolderOpen className="w-3.5 h-3.5 text-white/90" />
          <span>工作簿列表</span>
        </button>

        {editingTitle ? (
          <input
            type="text"
            value={draftTitle}
            autoFocus
            onChange={(e) => setDraftTitle(e.target.value)}
            onBlur={() => {
              setEditingTitle(false);
              if (draftTitle.trim() && draftTitle.trim() !== title) {
                onRenameWorkbook(draftTitle.trim());
              }
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                setEditingTitle(false);
                if (draftTitle.trim() && draftTitle.trim() !== title) {
                  onRenameWorkbook(draftTitle.trim());
                }
              } else if (e.key === 'Escape') {
                setDraftTitle(title);
                setEditingTitle(false);
              }
            }}
            className="text-sm font-semibold text-slate-900 bg-white border border-white rounded px-2 py-0.5 outline-none min-w-[180px] max-w-[320px]"
          />
        ) : (
          <button
            type="button"
            onClick={() => setEditingTitle(true)}
            data-tip="点击重命名当前工作簿"
            className="text-sm font-semibold text-white hover:bg-white/15 px-2 py-1 rounded truncate max-w-[260px] transition-colors cursor-text"
          >
            {title}
          </button>
        )}

        {connectionState !== 'connected' && (
          <span
            data-tip="协同服务连接中断，正在尝试重新同步"
            className="flex items-center gap-1 text-xs text-amber-200 whitespace-nowrap shrink-0 ml-1"
          >
            <WifiOff className="w-3.5 h-3.5" />
            <span>{connectionState === 'reconnecting' ? '正在重连同步...' : '正在连接...'}</span>
          </span>
        )}
      </div>

      {/* Right Zone: Follow Banner + Live Collaborators + Activity + Import/Export + Share */}
      <div className="flex items-center gap-2 shrink-0">
        {followedCollab && (
          <button
            type="button"
            onClick={() => onToggleFollowCollaborator(followedCollab.clientId)}
            data-tip="点击退出跟随协作者视角"
            className="flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium bg-white/20 text-white border border-white/30 rounded-md hover:bg-white/30 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Eye className="w-3.5 h-3.5 text-white" />
            <span className="max-w-[120px] truncate">跟随 {followedCollab.name}</span>
            <span className="text-white/80 text-[11px]">退出</span>
          </button>
        )}

        {/* Active Collaborators Popover */}
        <div className="relative flex items-center gap-1.5 mr-0.5" ref={membersRef}>
          {otherCollaborators.length > 0 && (
            <div className="flex items-center -space-x-1.5 mr-0.5">
              {otherCollaborators.slice(0, 5).map((c) => (
                <button
                  key={c.clientId}
                  type="button"
                  onClick={() => onJumpToCollaborator(c)}
                  data-tip={`${c.name} (${formatCollabLocation(c)}) · 点击定位`}
                  style={{ backgroundColor: c.color }}
                  className={`w-7 h-7 rounded-full text-white text-xs font-semibold flex items-center justify-center ring-2 hover:scale-105 transition-transform cursor-pointer ${
                    followingClientId === c.clientId ? 'ring-white' : 'ring-[#007A55]'
                  }`}
                >
                  {c.name.slice(0, 1)}
                </button>
              ))}
              {otherCollaborators.length > 5 && (
                <button
                  type="button"
                  onClick={() => setMembersOpen((v) => !v)}
                  data-tip={`查看全部 ${otherCollaborators.length} 位在线协作者`}
                  className="w-7 h-7 rounded-full bg-white/20 text-white text-xs font-medium flex items-center justify-center ring-2 ring-[#007A55] cursor-pointer"
                >
                  +{otherCollaborators.length - 5}
                </button>
              )}
            </div>
          )}

          {editingName ? (
            <input
              type="text"
              value={draftName}
              autoFocus
              maxLength={20}
              onChange={(e) => setDraftName(e.target.value)}
              onBlur={() => {
                setEditingName(false);
                if (draftName.trim()) onRenameSelf(draftName.trim());
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  setEditingName(false);
                  if (draftName.trim()) onRenameSelf(draftName.trim());
                } else if (e.key === 'Escape') {
                  setDraftName(userName);
                  setEditingName(false);
                }
              }}
              className="text-xs font-medium text-slate-900 bg-white border border-white rounded px-2 py-1 w-28 outline-none"
            />
          ) : (
            <button
              type="button"
              onClick={() => setMembersOpen((v) => !v)}
              data-tip="查看在线协作者，支持定位与视角跟随"
              className={`flex items-center gap-1.5 px-2 py-1 text-xs rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                membersOpen
                  ? 'bg-white/20 text-white'
                  : 'text-white/90 hover:text-white hover:bg-white/15'
              }`}
            >
              <span
                className="w-2.5 h-2.5 rounded-full shrink-0 ring-1 ring-white/50"
                style={{ backgroundColor: selfCollab?.color || '#34d399' }}
              />
              <span className="max-w-[84px] truncate font-medium">{userName}</span>
              <span className="text-white/45">·</span>
              <Users className="w-3.5 h-3.5 text-white/80" />
              <span className="tabular-nums text-white/90">{collaborators.length} 人在线</span>
            </button>
          )}

          {membersOpen && (
            <div className="absolute right-0 top-full mt-1.5 w-80 bg-white border border-slate-200 rounded-xl shadow-xl z-50 overflow-hidden">
              <div className="px-3.5 py-2.5 border-b border-slate-100 flex items-center justify-between">
                <span className="text-xs font-semibold text-slate-900">
                  在线协作者 · {collaborators.length}
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setMembersOpen(false);
                    setEditingName(true);
                  }}
                  data-tip="更改当前显示的协作者昵称"
                  className="text-[11px] text-emerald-700 hover:underline flex items-center gap-1 cursor-pointer"
                >
                  <Pencil className="w-3 h-3" />
                  <span>修改我的昵称</span>
                </button>
              </div>

              <div className="max-h-72 overflow-y-auto divide-y divide-slate-100">
                {/* Self row */}
                <div className="px-3.5 py-2.5 flex items-center justify-between gap-2 bg-slate-50/60">
                  <div className="flex items-center gap-2 min-w-0">
                    <span
                      style={{ backgroundColor: selfCollab?.color || '#059669' }}
                      className="w-6 h-6 rounded-full text-white text-xs font-semibold flex items-center justify-center shrink-0"
                    >
                      {userName.slice(0, 1)}
                    </span>
                    <div className="min-w-0">
                      <div className="text-xs font-medium text-slate-900 truncate">
                        {userName} <span className="text-slate-400 font-normal">(我)</span>
                      </div>
                      <div className="text-[11px] text-slate-500 truncate">
                        {selfCollab ? formatCollabLocation(selfCollab) : '当前在线'}
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      setMembersOpen(false);
                      onLogout();
                    }}
                    data-tip="退出登录并返回元启表格登录页"
                    className="h-6 px-2 text-[11px] text-slate-600 hover:text-red-700 hover:bg-red-50 rounded flex items-center gap-1 cursor-pointer shrink-0 transition-colors"
                  >
                    <LogOut className="w-3 h-3" />
                    <span>退出登录</span>
                  </button>
                </div>

                {otherCollaborators.length === 0 ? (
                  <div className="px-4 py-5 text-center text-xs text-slate-400">
                    暂无其他协作者，点击右上角「协同分享」邀请成员加入同一表格。
                  </div>
                ) : (
                  otherCollaborators.map((c) => {
                    const isFollowing = followingClientId === c.clientId;
                    return (
                      <div
                        key={c.clientId}
                        className="px-3.5 py-2.5 flex items-center justify-between gap-2 hover:bg-slate-50"
                      >
                        <div className="flex items-center gap-2 min-w-0">
                          <span
                            style={{ backgroundColor: c.color }}
                            className="w-6 h-6 rounded-full text-white text-xs font-semibold flex items-center justify-center shrink-0"
                          >
                            {c.name.slice(0, 1)}
                          </span>
                          <div className="min-w-0">
                            <div className="text-xs font-medium text-slate-900 truncate">
                              {c.name}
                            </div>
                            <div className="text-[11px] text-slate-500 truncate font-mono-tabular">
                              {formatCollabLocation(c)}
                            </div>
                          </div>
                        </div>

                        <div className="flex items-center gap-1 shrink-0">
                          <button
                            type="button"
                            onClick={() => {
                              onJumpToCollaborator(c);
                              setMembersOpen(false);
                            }}
                            data-tip="跳转到TA当前所在单元格"
                            className="h-6 px-2 text-[11px] text-slate-600 hover:text-slate-900 hover:bg-slate-200/70 rounded flex items-center gap-1 cursor-pointer"
                          >
                            <Crosshair className="w-3 h-3" />
                            <span>定位</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              onToggleFollowCollaborator(c.clientId);
                              setMembersOpen(false);
                            }}
                            data-tip={isFollowing ? '取消跟随TA的视角' : '实时跟随TA的视角移动'}
                            className={`h-6 px-2 text-[11px] rounded flex items-center gap-1 cursor-pointer transition-colors ${
                              isFollowing
                                ? 'bg-emerald-100 text-emerald-800 font-medium'
                                : 'text-emerald-700 hover:bg-emerald-50'
                            }`}
                          >
                            {isFollowing ? (
                              <>
                                <EyeOff className="w-3 h-3" />
                                <span>取消</span>
                              </>
                            ) : (
                              <>
                                <Eye className="w-3 h-3" />
                                <span>跟随</span>
                              </>
                            )}
                          </button>
                        </div>
                      </div>
                    );
                  })
                )}
              </div>
            </div>
          )}
        </div>

        {/* Collaborative Activity & Comments Drawer Trigger */}
        <button
          type="button"
          onClick={() => onOpenActivityDrawer('activity')}
          data-tip="查看实时数据修改记录与单元格批注"
          className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-white bg-white/10 border border-white/20 hover:bg-white/20 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <Clock className="w-3.5 h-3.5 text-white/90" />
          <span>修改记录</span>
          {(unreadActivityCount > 0 || openCommentCount > 0) && (
            <span className="text-[11px] font-mono-tabular text-emerald-100">
              · {unreadActivityCount > 0 ? unreadActivityCount : openCommentCount}
            </span>
          )}
        </button>

        {/* Version History & Restore Drawer Trigger */}
        <button
          type="button"
          onClick={() => onOpenActivityDrawer('versions')}
          data-tip="查看历史版本快照，支持对比预览或一键恢复"
          className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-white bg-white/10 border border-white/20 hover:bg-white/20 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <History className="w-3.5 h-3.5 text-white/90" />
          <span>版本历史</span>
        </button>

        {/* Data Permissions Button */}
        <button
          type="button"
          onClick={onOpenPermissions}
          data-tip="管理工作表数据访问、只读与编辑权限"
          className={`flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
            isActivePermissionRestricted
              ? 'bg-amber-400/20 border-amber-300/60 text-amber-100 hover:bg-amber-400/30'
              : 'bg-white/10 border-white/20 text-white hover:bg-white/20'
          }`}
        >
          <Shield
            className={`w-3.5 h-3.5 ${
              isActivePermissionRestricted ? 'text-amber-200' : 'text-white/90'
            }`}
          />
          <span>权限</span>
          {isActivePermissionRestricted && activePermissionLabel && (
            <span className="text-[11px] text-amber-200">· {activePermissionLabel}</span>
          )}
        </button>

        {/* File Import / Export Dropdown */}
        <div className="relative" ref={exportRef}>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={(e) => {
              const file = e.target.files?.[0];
              if (file) {
                onImportFile(file);
                e.target.value = '';
              }
            }}
          />
          <button
            type="button"
            onClick={() => setExportOpen((v) => !v)}
            data-tip="导入本地 Excel/CSV 文件，或导出当前表格"
            className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-white bg-white/10 border border-white/20 hover:bg-white/20 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5 text-white/90" />
            <span>导入 / 导出</span>
          </button>

          {exportOpen && (
            <div className="absolute right-0 mt-1.5 w-48 bg-white border border-slate-200 rounded-lg shadow-lg py-1 z-50">
              <button
                type="button"
                onClick={() => {
                  setExportOpen(false);
                  fileInputRef.current?.click();
                }}
                data-tip="上传本地 .xlsx / .xls / .csv 文件为新工作表"
                className="w-full px-3 py-2 text-left text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5 text-slate-500" />
                <span>导入 XLSX / CSV 工作表</span>
              </button>
              <div className="my-1 border-t border-slate-100" />
              <button
                type="button"
                onClick={() => {
                  setExportOpen(false);
                  onExportXlsx();
                }}
                data-tip="将整个工作簿导出为 Excel (.xlsx) 文件"
                className="w-full px-3 py-2 text-left text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2 cursor-pointer"
              >
                <Download className="w-3.5 h-3.5 text-emerald-700" />
                <span>导出为 Excel (.xlsx)</span>
              </button>
              <button
                type="button"
                disabled={!canExportActiveSheet}
                onClick={() => {
                  setExportOpen(false);
                  onExportCsv();
                }}
                data-tip={canExportActiveSheet ? '导出当前工作表为纯文本 CSV 文件' : '当前工作表权限禁止导出'}
                className="w-full px-3 py-2 text-left text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
              >
                <Download className="w-3.5 h-3.5 text-slate-500" />
                <span>{canExportActiveSheet ? '导出当前表为 CSV' : '当前表禁止只读导出'}</span>
              </button>
            </div>
          )}
        </div>

        {/* Share Collaboration Popover */}
        <div className="relative" ref={shareRef}>
          <button
            type="button"
            onClick={() => {
              setGuestSeed(Math.random().toString(36).slice(2, 6));
              setShareOpen((v) => !v);
            }}
            data-tip="获取协同链接，邀请团队成员实时共同编辑"
            className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-[#007A55] bg-white hover:bg-emerald-50 rounded-md shadow-sm transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Share2 className="w-3.5 h-3.5" />
            <span>协同分享</span>
          </button>

          {shareOpen && (
            <div className="absolute right-0 mt-1.5 w-80 bg-white border border-slate-200 rounded-lg shadow-lg p-3.5 z-50">
              <div className="text-xs font-semibold text-slate-900 mb-1">邀请团队实时协同</div>
              <p className="text-xs text-slate-500 mb-2.5 leading-relaxed">
                拥有此链接的成员可直接加入当前表格房间，实时查看光标与同步编辑。
              </p>
              <div className="flex items-center gap-1.5 mb-2.5">
                <input
                  type="text"
                  readOnly
                  value={shareUrl}
                  onFocus={(e) => e.target.select()}
                  className="flex-1 text-xs font-mono-tabular bg-slate-50 border border-slate-200 rounded px-2 py-1.5 text-slate-700 outline-none"
                />
                <button
                  type="button"
                  onClick={handleCopyShareUrl}
                  data-tip="复制当前表格协同链接到剪贴板"
                  className="flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium bg-slate-900 text-white rounded hover:bg-slate-800 transition-colors shrink-0 cursor-pointer"
                >
                  {copied ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                  <span>{copied ? '已复制' : '复制'}</span>
                </button>
              </div>
              <div className="space-y-1.5">
                <a
                  href={shareUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  onClick={() => setShareOpen(false)}
                  data-tip="在新标签页以同身份打开并体验多人协同"
                  className="flex items-center justify-center gap-1.5 w-full py-1.5 text-xs font-medium text-emerald-700 bg-emerald-50 hover:bg-emerald-100 rounded transition-colors"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  <span>在新标签页打开并测试双人协同</span>
                </a>
                <a
                  href={guestTestUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  onClick={() => setShareOpen(false)}
                  data-tip="模拟另一位新协作者打开此表格，测试权限效果"
                  className="flex items-center justify-center gap-1.5 w-full py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded transition-colors"
                >
                  <Users className="w-3.5 h-3.5" />
                  <span>以新成员身份在新标签页测试权限</span>
                </a>
              </div>
            </div>
          )}
        </div>
      </div>
    </header>
  );
};
