import React, { useMemo, useState } from 'react';
import {
  BookmarkPlus,
  CheckCircle2,
  Clock,
  Crosshair,
  Eye,
  History,
  MessageSquare,
  RotateCcw,
  Trash2,
  X,
} from 'lucide-react';
import type {
  ActivityEntry,
  CellComment,
  SheetData,
  WorkbookVersion,
  WorkbookVersionKind,
} from '../types/spreadsheet';
import { colIndexToLetter } from '../engine/formula';

export type CollabDrawerTab = 'activity' | 'versions' | 'comments';

interface CollabActivityDrawerProps {
  open: boolean;
  initialTab?: CollabDrawerTab;
  activities: ActivityEntry[];
  versions: WorkbookVersion[];
  currentRevision: number;
  comments: CellComment[];
  sheets: SheetData[];
  currentUserId: string;
  canEditAnySheet: boolean;
  canRestoreVersions: boolean;
  onJumpToCell: (sheetId: string, cellKey: string) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  onDeleteComment: (commentId: string) => void;
  onCreateVersion: (label?: string) => void;
  onPreviewVersion: (versionId: string) => void;
  onRestoreVersion: (versionId: string) => void;
  onClose: () => void;
}

function formatTime(ts: number): string {
  const diff = Date.now() - ts;
  if (diff < 60_000) return '刚刚';
  if (diff < 3600_000) return `${Math.floor(diff / 60_000)} 分钟前`;
  const d = new Date(ts);
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

function formatVersionDateTime(ts: number): string {
  const d = new Date(ts);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function formatKeyAddr(key: string): string {
  const [rStr, cStr] = key.split(',');
  const r = Number(rStr);
  const c = Number(cStr);
  if (!Number.isFinite(r) || !Number.isFinite(c)) return key;
  return `${colIndexToLetter(c)}${r + 1}`;
}

function getVersionKindMeta(kind: WorkbookVersionKind): { label: string; badgeClass: string } {
  switch (kind) {
    case 'initial':
      return { label: '初始版本', badgeClass: 'bg-slate-100 text-slate-700 border-slate-200' };
    case 'manual':
      return { label: '手动保存', badgeClass: 'bg-emerald-50 text-emerald-700 border-emerald-200' };
    case 'restore_backup':
      return { label: '恢复前备份', badgeClass: 'bg-amber-50 text-amber-700 border-amber-200' };
    case 'auto':
    default:
      return { label: '自动快照', badgeClass: 'bg-sky-50 text-sky-700 border-sky-200' };
  }
}

export const CollabActivityDrawer: React.FC<CollabActivityDrawerProps> = ({
  open,
  initialTab = 'activity',
  activities,
  versions,
  currentRevision,
  comments,
  sheets,
  currentUserId,
  canEditAnySheet,
  canRestoreVersions,
  onJumpToCell,
  onResolveComment,
  onDeleteComment,
  onCreateVersion,
  onPreviewVersion,
  onRestoreVersion,
  onClose,
}) => {
  const [tab, setTab] = useState<CollabDrawerTab>(initialTab);
  const [activityFilter, setActivityFilter] = useState<'all' | 'edits' | 'comments' | 'structure'>('all');
  const [commentFilter, setCommentFilter] = useState<'open' | 'resolved'>('open');
  const [snapshotLabel, setSnapshotLabel] = useState('');
  const [confirmRestoreId, setConfirmRestoreId] = useState<string | null>(null);

  React.useEffect(() => {
    if (open) {
      setTab(initialTab);
      setConfirmRestoreId(null);
    }
  }, [open, initialTab]);

  const sheetMap = useMemo(() => {
    const m = new Map<string, string>();
    for (const s of sheets) m.set(s.id, s.name);
    return m;
  }, [sheets]);

  const filteredActivities = useMemo(() => {
    if (activityFilter === 'all') return activities;
    if (activityFilter === 'edits') {
      return activities.filter((a) => a.type === 'cell_edit' || a.type === 'cell_batch');
    }
    if (activityFilter === 'comments') {
      return activities.filter((a) => a.type === 'comment_add' || a.type === 'comment_resolve');
    }
    return activities.filter(
      (a) =>
        a.type === 'col_type' ||
        a.type === 'group_by' ||
        a.type === 'sheet_op' ||
        a.type === 'doc_rename' ||
        a.type === 'version_restore'
    );
  }, [activities, activityFilter]);

  const sortedVersions = useMemo(
    () => [...versions].sort((a, b) => b.createdAt - a.createdAt),
    [versions]
  );

  const openComments = useMemo(() => comments.filter((c) => !c.resolved), [comments]);
  const resolvedComments = useMemo(() => comments.filter((c) => Boolean(c.resolved)), [comments]);
  const visibleComments = commentFilter === 'open' ? openComments : resolvedComments;

  if (!open) return null;

  const handleSaveSnapshot = (e: React.FormEvent) => {
    e.preventDefault();
    if (!canEditAnySheet) return;
    onCreateVersion(snapshotLabel.trim() || undefined);
    setSnapshotLabel('');
  };

  return (
    <div className="fixed inset-y-0 right-0 w-[400px] max-w-[94vw] bg-white border-l border-slate-200 shadow-2xl z-40 flex flex-col">
      {/* Header */}
      <div className="h-12 px-3.5 border-b border-slate-200 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-lg overflow-x-auto">
          <button
            type="button"
            onClick={() => setTab('activity')}
            data-tip="查看逐条单元格与结构修改流水"
            className={`h-7 px-2.5 text-xs rounded-md transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer ${
              tab === 'activity'
                ? 'bg-white text-slate-900 font-semibold shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <Clock className="w-3.5 h-3.5" />
            <span>修改记录</span>
          </button>
          <button
            type="button"
            onClick={() => setTab('versions')}
            data-tip="查看工作簿完整快照，支持预览与版本回滚"
            className={`h-7 px-2.5 text-xs rounded-md transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer ${
              tab === 'versions'
                ? 'bg-white text-slate-900 font-semibold shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <History className="w-3.5 h-3.5" />
            <span>版本恢复</span>
            {versions.length > 0 && (
              <span className="text-[11px] font-mono-tabular text-slate-500">
                {versions.length}
              </span>
            )}
          </button>
          <button
            type="button"
            onClick={() => setTab('comments')}
            data-tip="集中查看所有待处理与已解决的单元格批注"
            className={`h-7 px-2.5 text-xs rounded-md transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer ${
              tab === 'comments'
                ? 'bg-white text-slate-900 font-semibold shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <MessageSquare className="w-3.5 h-3.5" />
            <span>批注</span>
            {openComments.length > 0 && (
              <span className="text-[11px] font-mono-tabular text-emerald-700">
                {openComments.length}
              </span>
            )}
          </button>
        </div>

        <button
          type="button"
          onClick={onClose}
          data-tip="关闭面板"
          aria-label="关闭历史与批注抽屉"
          className="p-1.5 text-slate-400 hover:text-slate-700 rounded cursor-pointer shrink-0"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Sub-header Filter / Action Bar */}
      {tab === 'activity' && (
        <div className="px-4 py-2 border-b border-slate-100 flex items-center gap-1 bg-slate-50/50 shrink-0 overflow-x-auto">
          {(
            [
              { id: 'all', label: '全部' },
              { id: 'edits', label: '数据修改' },
              { id: 'comments', label: '批注' },
              { id: 'structure', label: '版本与结构' },
            ] as const
          ).map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => setActivityFilter(f.id)}
              className={`h-6 px-2.5 text-xs rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activityFilter === f.id
                  ? 'bg-emerald-100 text-emerald-800 font-medium'
                  : 'text-slate-600 hover:bg-slate-200/60'
              }`}
            >
              {f.label}
            </button>
          ))}
        </div>
      )}

      {tab === 'versions' && (
        <div className="px-4 py-3 border-b border-slate-200 bg-slate-50/70 space-y-2.5 shrink-0">
          <div className="flex items-center justify-between text-xs text-slate-600">
            <span>
              当前修订号：<span className="font-mono-tabular font-semibold text-slate-900">r{currentRevision}</span>
            </span>
            <span className="text-[11px] text-slate-400">每次数据变更会自动沉淀版本节点</span>
          </div>
          {canEditAnySheet && (
            <form onSubmit={handleSaveSnapshot} className="flex items-center gap-2">
              <input
                type="text"
                value={snapshotLabel}
                onChange={(e) => setSnapshotLabel(e.target.value)}
                maxLength={60}
                placeholder="输入版本备注（可选），如：定稿前备份"
                className="flex-1 min-w-0 h-8 px-2.5 text-xs bg-white border border-slate-200 rounded-md focus:outline-none focus:border-emerald-600 text-slate-800 placeholder:text-slate-400"
              />
              <button
                type="submit"
                data-tip="为当前表格立即保存一个可随时恢复的版本节点"
                className="h-8 px-3 text-xs font-medium bg-emerald-700 hover:bg-emerald-800 text-white rounded-md transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <BookmarkPlus className="w-3.5 h-3.5" />
                <span>保存快照</span>
              </button>
            </form>
          )}
          {!canRestoreVersions && (
            <div className="text-[11px] text-amber-700 bg-amber-50 border border-amber-200 rounded px-2.5 py-1.5">
              您当前对部分工作表无编辑权限，仅可预览版本快照，不可执行整本恢复。
            </div>
          )}
        </div>
      )}

      {tab === 'comments' && (
        <div className="px-4 py-2 border-b border-slate-100 flex items-center gap-1.5 bg-slate-50/50 shrink-0">
          <button
            type="button"
            onClick={() => setCommentFilter('open')}
            className={`h-6 px-2.5 text-xs rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer tabular-nums ${
              commentFilter === 'open'
                ? 'bg-emerald-100 text-emerald-800 font-medium'
                : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            待处理 ({openComments.length})
          </button>
          <button
            type="button"
            onClick={() => setCommentFilter('resolved')}
            className={`h-6 px-2.5 text-xs rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer tabular-nums ${
              commentFilter === 'resolved'
                ? 'bg-emerald-100 text-emerald-800 font-medium'
                : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            已解决 ({resolvedComments.length})
          </button>
        </div>
      )}

      {/* Body */}
      <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
        {tab === 'activity' &&
          (filteredActivities.length === 0 ? (
            <div className="px-6 py-12 text-center text-xs text-slate-400">
              暂无协同操作记录，团队成员编辑单元格、调整字段或恢复版本后会实时记录在此。
            </div>
          ) : (
            filteredActivities.map((act) => (
              <div key={act.id} className="px-4 py-3 hover:bg-slate-50/80 transition-colors">
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-center gap-2 min-w-0">
                    <span
                      style={{ backgroundColor: act.actorColor }}
                      className="w-5 h-5 rounded-full text-white text-[10px] font-semibold flex items-center justify-center shrink-0"
                    >
                      {act.actorName.slice(0, 1)}
                    </span>
                    <span className="text-xs font-semibold text-slate-900 truncate">
                      {act.actorName}
                    </span>
                    {act.type === 'version_restore' && (
                      <span className="px-1.5 py-0.5 text-[10px] font-medium bg-emerald-50 text-emerald-700 border border-emerald-200 rounded shrink-0">
                        版本恢复
                      </span>
                    )}
                  </div>
                  <span className="text-[11px] text-slate-400 tabular-nums shrink-0">
                    {formatTime(act.createdAt)}
                  </span>
                </div>

                <div className="mt-1 pl-7 space-y-1">
                  <div className="text-xs text-slate-700 leading-relaxed">{act.summary}</div>
                  {act.detail && (
                    <div className="text-[11px] font-mono-tabular text-slate-500 bg-slate-100/80 px-2 py-1 rounded break-all">
                      {act.detail}
                    </div>
                  )}
                  {act.sheetId && act.cellKey && (
                    <button
                      type="button"
                      onClick={() => onJumpToCell(act.sheetId!, act.cellKey!)}
                      data-tip="在表格中选中并定位到该单元格"
                      className="inline-flex items-center gap-1 text-[11px] font-medium text-emerald-700 hover:text-emerald-800 hover:underline cursor-pointer"
                    >
                      <Crosshair className="w-3 h-3" />
                      <span>定位到单元格</span>
                    </button>
                  )}
                </div>
              </div>
            ))
          ))}

        {tab === 'versions' &&
          (sortedVersions.length === 0 ? (
            <div className="px-6 py-12 text-center text-xs text-slate-400 space-y-2">
              <p>暂无历史版本快照。</p>
              <p>点击上方「保存快照」或修改任意单元格，系统将自动保留初始基准与后续版本。</p>
            </div>
          ) : (
            sortedVersions.map((ver) => {
              const kindMeta = getVersionKindMeta(ver.kind);
              const totalCells = ver.sheetStats.reduce((sum, s) => sum + s.nonEmptyCells, 0);
              const isConfirming = confirmRestoreId === ver.id;

              return (
                <div key={ver.id} className="px-4 py-3.5 hover:bg-slate-50/80 transition-colors space-y-2">
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex items-center gap-1.5 flex-wrap min-w-0">
                      <span
                        className={`px-1.5 py-0.5 text-[10px] font-medium border rounded whitespace-nowrap ${kindMeta.badgeClass}`}
                      >
                        {kindMeta.label}
                      </span>
                      <span className="text-[11px] font-mono-tabular font-semibold text-slate-700 bg-slate-100 px-1.5 py-0.5 rounded">
                        r{ver.revision}
                      </span>
                      <span className="text-xs font-semibold text-slate-900 truncate">
                        {ver.label || ver.summary}
                      </span>
                    </div>
                    <span className="text-[11px] font-mono-tabular text-slate-400 shrink-0">
                      {formatVersionDateTime(ver.createdAt)}
                    </span>
                  </div>

                  {ver.label && ver.summary && ver.label !== ver.summary && (
                    <div className="text-[11px] text-slate-600 leading-relaxed">{ver.summary}</div>
                  )}

                  <div className="flex items-center justify-between gap-2 pt-0.5">
                    <div className="flex items-center gap-2 min-w-0 text-[11px] text-slate-500">
                      <span
                        style={{ backgroundColor: ver.actorColor }}
                        className="w-4 h-4 rounded-full text-white text-[9px] font-semibold flex items-center justify-center shrink-0"
                      >
                        {ver.actorName.slice(0, 1)}
                      </span>
                      <span className="truncate font-medium text-slate-700">{ver.actorName}</span>
                      <span className="text-slate-300">·</span>
                      <span className="font-mono-tabular whitespace-nowrap">
                        {ver.sheetStats.length} 表 / {totalCells} 格
                      </span>
                    </div>

                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => onPreviewVersion(ver.id)}
                        data-tip="预览此版本内容及与当前的差异"
                        className="h-6 px-2 text-[11px] font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded flex items-center gap-1 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        <Eye className="w-3 h-3 text-slate-500" />
                        <span>预览</span>
                      </button>

                      {canRestoreVersions &&
                        (isConfirming ? (
                          <>
                            <button
                              type="button"
                              onClick={() => {
                                onRestoreVersion(ver.id);
                                setConfirmRestoreId(null);
                              }}
                              className="h-6 px-2 text-[11px] font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              确认恢复
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmRestoreId(null)}
                              className="h-6 px-2 text-[11px] text-slate-600 bg-slate-100 hover:bg-slate-200 rounded whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              取消
                            </button>
                          </>
                        ) : (
                          <button
                            type="button"
                            onClick={() => setConfirmRestoreId(ver.id)}
                            data-tip="将整本工作簿恢复到此历史版本（会自动备份当前版本）"
                            className="h-6 px-2 text-[11px] font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 hover:bg-emerald-100 rounded flex items-center gap-1 whitespace-nowrap shrink-0 cursor-pointer"
                          >
                            <RotateCcw className="w-3 h-3" />
                            <span>恢复</span>
                          </button>
                        ))}
                    </div>
                  </div>
                </div>
              );
            })
          ))}

        {tab === 'comments' &&
          (visibleComments.length === 0 ? (
            <div className="px-6 py-12 text-center text-xs text-slate-400">
              {commentFilter === 'open'
                ? '当前没有待处理的单元格批注。右键点击任意单元格即可发起批注讨论。'
                : '暂无已解决的批注记录。'}
            </div>
          ) : (
            visibleComments
              .slice()
              .sort((a, b) => b.createdAt - a.createdAt)
              .map((cmt) => {
                const sName = sheetMap.get(cmt.sheetId) || '工作表';
                return (
                  <div key={cmt.id} className="px-4 py-3 space-y-1.5 hover:bg-slate-50/70">
                    <div className="flex items-center justify-between gap-2">
                      <button
                        type="button"
                        onClick={() => onJumpToCell(cmt.sheetId, cmt.cellKey)}
                        className="text-xs font-medium text-emerald-700 hover:underline flex items-center gap-1 cursor-pointer truncate"
                      >
                        <Crosshair className="w-3 h-3 shrink-0" />
                        <span className="truncate">
                          {sName} · <span className="font-mono-tabular">{formatKeyAddr(cmt.cellKey)}</span>
                        </span>
                      </button>
                      <span className="text-[11px] text-slate-400 tabular-nums shrink-0">
                        {formatTime(cmt.createdAt)}
                      </span>
                    </div>

                    <div className="flex items-center gap-1.5">
                      <span
                        style={{ backgroundColor: cmt.authorColor }}
                        className="w-4 h-4 rounded-full text-white text-[9px] font-semibold flex items-center justify-center shrink-0"
                      >
                        {cmt.authorName.slice(0, 1)}
                      </span>
                      <span className="text-xs font-medium text-slate-800">{cmt.authorName}</span>
                    </div>

                    <p className="text-xs text-slate-700 leading-relaxed whitespace-pre-wrap break-words">
                      {cmt.content}
                    </p>

                    <div className="flex items-center gap-3 pt-0.5">
                      <button
                        type="button"
                        onClick={() => onResolveComment(cmt.id, !cmt.resolved)}
                        className="text-[11px] text-slate-500 hover:text-emerald-700 flex items-center gap-1 cursor-pointer"
                      >
                        {cmt.resolved ? (
                          <>
                            <RotateCcw className="w-3 h-3" />
                            <span>重新打开</span>
                          </>
                        ) : (
                          <>
                            <CheckCircle2 className="w-3 h-3" />
                            <span>标记已解决</span>
                          </>
                        )}
                      </button>
                      {cmt.authorId === currentUserId && (
                        <button
                          type="button"
                          onClick={() => onDeleteComment(cmt.id)}
                          className="text-[11px] text-slate-400 hover:text-red-600 flex items-center gap-1 cursor-pointer"
                        >
                          <Trash2 className="w-3 h-3" />
                          <span>删除</span>
                        </button>
                      )}
                    </div>
                  </div>
                );
              })
          ))}
      </div>
    </div>
  );
};

