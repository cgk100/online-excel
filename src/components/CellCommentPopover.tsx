import React, { useEffect, useRef, useState } from 'react';
import { AtSign, CheckCircle2, MessageSquare, RotateCcw, Send, Trash2, X } from 'lucide-react';
import type { CellComment, Collaborator } from '../types/spreadsheet';
import { colIndexToLetter } from '../engine/formula';

interface CellCommentPopoverProps {
  open: boolean;
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  columnTitle?: string;
  comments: CellComment[];
  collaborators: Collaborator[];
  currentUserId: string;
  lastUpdatedBy?: string;
  lastUpdatedAt?: number;
  onAddComment: (content: string, mentions?: string[]) => void;
  onResolveComment: (commentId: string, resolved: boolean) => void;
  onDeleteComment: (commentId: string) => void;
  onClose: () => void;
}

function formatShortTime(ts: number): string {
  const d = new Date(ts);
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${hh}:${mm}`;
}

export const CellCommentPopover: React.FC<CellCommentPopoverProps> = ({
  open,
  sheetName,
  row,
  col,
  columnTitle,
  comments,
  collaborators,
  currentUserId,
  lastUpdatedBy,
  lastUpdatedAt,
  onAddComment,
  onResolveComment,
  onDeleteComment,
  onClose,
}) => {
  const [draft, setDraft] = useState('');
  const [mentionOpen, setMentionOpen] = useState(false);
  const panelRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    if (!open) return;
    setTimeout(() => inputRef.current?.focus(), 30);
    function handleOutside(e: MouseEvent) {
      if (panelRef.current && !panelRef.current.contains(e.target as Node)) {
        onClose();
      }
    }
    function handleEsc(e: KeyboardEvent) {
      if (e.key === 'Escape') onClose();
    }
    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [open, onClose]);

  if (!open) return null;

  const addr = `${colIndexToLetter(col)}${row + 1}`;
  const uniqueNames = Array.from(new Set(collaborators.map((c) => c.name))).filter(Boolean);

  const handleSubmit = () => {
    const clean = draft.trim();
    if (!clean) return;
    const mentions = uniqueNames.filter((name) => clean.includes(`@${name}`));
    onAddComment(clean, mentions.length > 0 ? mentions : undefined);
    setDraft('');
    setMentionOpen(false);
  };

  return (
    <div
      ref={panelRef}
      className="fixed top-24 right-6 w-[340px] max-w-[calc(100vw-24px)] bg-white border border-slate-200 rounded-xl shadow-2xl z-50 flex flex-col overflow-hidden"
    >
      {/* Header */}
      <div className="px-3.5 py-2.5 border-b border-slate-100 flex items-center justify-between gap-2 bg-slate-50/70">
        <div className="flex items-center gap-2 min-w-0">
          <MessageSquare className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
          <div className="text-xs font-semibold text-slate-900 truncate">
            {sheetName} · <span className="font-mono-tabular">{addr}</span>
            {columnTitle ? <span className="text-slate-500 font-normal"> ({columnTitle})</span> : null}
          </div>
        </div>
        <button
          type="button"
          onClick={onClose}
          data-tip="关闭批注面板"
          aria-label="关闭批注面板"
          className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer shrink-0"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Last edit attribution */}
      {lastUpdatedBy && (
        <div className="px-3.5 py-1.5 border-b border-slate-100 text-[11px] text-slate-500 flex items-center gap-1.5 tabular-nums bg-white">
          <span>最近修改：</span>
          <span className="font-medium text-slate-700">{lastUpdatedBy}</span>
          {lastUpdatedAt && (
            <>
              <span aria-hidden="true">·</span>
              <span>{formatShortTime(lastUpdatedAt)}</span>
            </>
          )}
        </div>
      )}

      {/* Comment list */}
      <div className="max-h-72 overflow-y-auto divide-y divide-slate-100">
        {comments.length === 0 ? (
          <div className="px-4 py-6 text-center text-xs text-slate-400">
            暂无批注，在下方输入内容即可与协作者讨论此单元格。
          </div>
        ) : (
          comments.map((cmt) => (
            <div
              key={cmt.id}
              className={`px-3.5 py-2.5 space-y-1.5 ${cmt.resolved ? 'bg-slate-50/70 opacity-75' : 'bg-white'}`}
            >
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-1.5 min-w-0">
                  <span
                    style={{ backgroundColor: cmt.authorColor }}
                    className="w-5 h-5 rounded-full text-white text-[10px] font-semibold flex items-center justify-center shrink-0"
                  >
                    {cmt.authorName.slice(0, 1)}
                  </span>
                  <span className="text-xs font-medium text-slate-900 truncate">
                    {cmt.authorName}
                  </span>
                  <span className="text-[11px] text-slate-400 tabular-nums shrink-0">
                    {formatShortTime(cmt.createdAt)}
                  </span>
                </div>

                <div className="flex items-center gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={() => onResolveComment(cmt.id, !cmt.resolved)}
                    data-tip={cmt.resolved ? '重新打开此批注' : '标记此批注为已解决'}
                    className={`p-1 rounded text-xs cursor-pointer transition-colors ${
                      cmt.resolved
                        ? 'text-emerald-700 hover:bg-emerald-50'
                        : 'text-slate-400 hover:text-emerald-700 hover:bg-slate-100'
                    }`}
                  >
                    {cmt.resolved ? (
                      <RotateCcw className="w-3.5 h-3.5" />
                    ) : (
                      <CheckCircle2 className="w-3.5 h-3.5" />
                    )}
                  </button>
                  {cmt.authorId === currentUserId && (
                    <button
                      type="button"
                      onClick={() => onDeleteComment(cmt.id)}
                      data-tip="删除此条批注"
                      className="p-1 rounded text-slate-400 hover:text-red-600 hover:bg-red-50 cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>
              </div>

              <p
                className={`text-xs leading-relaxed whitespace-pre-wrap break-words ${
                  cmt.resolved ? 'line-through text-slate-500' : 'text-slate-700'
                }`}
              >
                {cmt.content}
              </p>

              {cmt.resolved && cmt.resolvedBy && (
                <div className="text-[11px] text-emerald-700">
                  已由 {cmt.resolvedBy} 解决
                </div>
              )}
            </div>
          ))
        )}
      </div>

      {/* Composer */}
      <div className="p-3 border-t border-slate-100 bg-slate-50/50 space-y-2 relative">
        {mentionOpen && uniqueNames.length > 0 && (
          <div className="absolute bottom-full left-3 right-3 mb-1 bg-white border border-slate-200 rounded-lg shadow-lg py-1 max-h-36 overflow-y-auto z-10">
            <div className="px-2.5 py-1 text-[11px] text-slate-400">选择要 @ 提及的协作者</div>
            {uniqueNames.map((name) => (
              <button
                key={name}
                type="button"
                onClick={() => {
                  setDraft((prev) => `${prev}${prev && !prev.endsWith(' ') ? ' ' : ''}@${name} `);
                  setMentionOpen(false);
                  inputRef.current?.focus();
                }}
                className="w-full px-2.5 py-1.5 text-left text-xs text-slate-700 hover:bg-emerald-50 hover:text-emerald-800 cursor-pointer"
              >
                @{name}
              </button>
            ))}
          </div>
        )}

        <textarea
          ref={inputRef}
          rows={2}
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.shiftKey) {
              e.preventDefault();
              handleSubmit();
            }
          }}
          placeholder="输入批注或协作意见（Enter 发送，Shift+Enter 换行）"
          className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-md focus:border-emerald-600 outline-none resize-none"
        />

        <div className="flex items-center justify-between gap-2">
          <button
            type="button"
            onClick={() => setMentionOpen((v) => !v)}
            data-tip="在批注中 @ 提及在线协作者"
            className="h-7 px-2 text-xs text-slate-600 hover:text-slate-900 hover:bg-slate-200/60 rounded flex items-center gap-1 cursor-pointer whitespace-nowrap shrink-0"
          >
            <AtSign className="w-3.5 h-3.5" />
            <span>提及协作者</span>
          </button>

          <button
            type="button"
            disabled={!draft.trim()}
            onClick={handleSubmit}
            data-tip="发送批注 (Enter)"
            className="h-7 px-3 text-xs font-medium bg-emerald-700 hover:bg-emerald-800 disabled:opacity-40 text-white rounded flex items-center gap-1 cursor-pointer whitespace-nowrap shrink-0"
          >
            <Send className="w-3 h-3" />
            <span>发送</span>
          </button>
        </div>
      </div>
    </div>
  );
};
