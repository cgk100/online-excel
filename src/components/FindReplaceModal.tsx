import React, { useState } from 'react';
import { ChevronDown, Replace, Search, X } from 'lucide-react';

interface FindReplaceModalProps {
  open: boolean;
  readOnly?: boolean;
  onClose: () => void;
  onFindNext: (query: string) => boolean;
  onReplaceOne: (query: string, replacement: string) => boolean;
  onReplaceAll: (query: string, replacement: string) => number;
}

export const FindReplaceModal: React.FC<FindReplaceModalProps> = ({
  open,
  readOnly = false,
  onClose,
  onFindNext,
  onReplaceOne,
  onReplaceAll,
}) => {
  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [statusMsg, setStatusMsg] = useState('');

  if (!open) return null;

  const handleFind = () => {
    if (!query) return;
    const found = onFindNext(query);
    setStatusMsg(found ? '' : '未找到匹配项');
  };

  const handleReplace = () => {
    if (!query) return;
    const ok = onReplaceOne(query, replacement);
    setStatusMsg(ok ? '已替换 1 处' : '未找到匹配项');
  };

  const handleReplaceAll = () => {
    if (!query) return;
    const count = onReplaceAll(query, replacement);
    setStatusMsg(count > 0 ? `已替换 ${count} 处` : '未找到匹配项');
  };

  return (
    <div className="fixed top-24 right-6 w-80 bg-white border border-slate-200 rounded-lg shadow-xl p-4 z-50 select-none">
      <div className="flex items-center justify-between mb-3">
        <div className="flex items-center gap-1.5 text-sm font-semibold text-slate-900">
          <Search className="w-4 h-4 text-emerald-700" />
          <span>查找与替换</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          data-tip="关闭查找替换"
          aria-label="关闭查找替换"
          className="p-1 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="space-y-2.5">
        <div>
          <label className="block text-xs text-slate-600 mb-1">查找内容</label>
          <input
            type="text"
            autoFocus
            value={query}
            onChange={(e) => {
              setQuery(e.target.value);
              setStatusMsg('');
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleFind();
              if (e.key === 'Escape') onClose();
            }}
            placeholder="输入关键字或数值..."
            className="w-full h-8 px-2.5 text-xs border border-slate-200 rounded focus:border-emerald-600 outline-none"
          />
        </div>

        {!readOnly && (
          <div>
            <label className="block text-xs text-slate-600 mb-1">替换为</label>
            <input
              type="text"
              value={replacement}
              onChange={(e) => setReplacement(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Escape') onClose();
              }}
              placeholder="输入替换内容..."
              className="w-full h-8 px-2.5 text-xs border border-slate-200 rounded focus:border-emerald-600 outline-none"
            />
          </div>
        )}

        {statusMsg && (
          <p className="text-xs text-slate-500">{statusMsg}</p>
        )}

        <div className="flex items-center justify-end gap-2 pt-1">
          <button
            type="button"
            onClick={handleFind}
            data-tip="查找下一个匹配单元格"
            className="h-7 px-2.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded flex items-center gap-1 cursor-pointer"
          >
            <ChevronDown className="w-3.5 h-3.5" />
            <span>下一个</span>
          </button>
          {!readOnly && (
            <>
              <button
                type="button"
                onClick={handleReplace}
                data-tip="替换当前选中的匹配项"
                className="h-7 px-2.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded flex items-center gap-1 cursor-pointer"
              >
                <Replace className="w-3.5 h-3.5" />
                <span>替换</span>
              </button>
              <button
                type="button"
                onClick={handleReplaceAll}
                data-tip="批量替换工作表内全部匹配内容"
                className="h-7 px-2.5 text-xs font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded cursor-pointer"
              >
                全部替换
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
};
