import React, { useEffect, useMemo, useState } from 'react';
import { FileSpreadsheet, PanelLeftClose, Plus, Search, Trash2, Users } from 'lucide-react';
import type { WorkbookSummary } from '../types/spreadsheet';

interface WorkbookDrawerProps {
  open: boolean;
  authToken: string;
  currentDocId: string;
  currentTitle?: string;
  selfUserId?: string;
  userName?: string;
  onClose: () => void;
  onSelectDoc: (docId: string) => void;
}

export const WorkbookDrawer: React.FC<WorkbookDrawerProps> = ({
  open,
  authToken,
  currentDocId,
  currentTitle,
  onClose,
  onSelectDoc,
}) => {
  const [list, setList] = useState<WorkbookSummary[]>([]);
  const [loading, setLoading] = useState(false);
  const [newTitle, setNewTitle] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [creating, setCreating] = useState(false);

  const loadList = async () => {
    if (!authToken) return;
    setLoading(true);
    try {
      const res = await fetch('/api/workbooks', {
        headers: { Authorization: `Bearer ${authToken}` },
      });
      if (res.ok) {
        const data = (await res.json()) as { workbooks: WorkbookSummary[] };
        setList(data.workbooks);
      }
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (open) {
      loadList();
    }
  }, [open, authToken, currentDocId, currentTitle]);

  const filteredList = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return list;
    return list.filter((wb) => wb.title.toLowerCase().includes(q));
  }, [list, searchQuery]);

  if (!open) return null;

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    const title = newTitle.trim() || '未命名协同表格';
    setCreating(true);
    try {
      const res = await fetch('/api/workbooks', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${authToken}`,
        },
        body: JSON.stringify({ title }),
      });
      if (res.ok) {
        const data = (await res.json()) as { workbook: { id: string } };
        setNewTitle('');
        setSearchQuery('');
        onSelectDoc(data.workbook.id);
        await loadList();
      }
    } finally {
      setCreating(false);
    }
  };

  const handleDelete = async (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    const res = await fetch(`/api/workbooks/${encodeURIComponent(id)}`, {
      method: 'DELETE',
      headers: { Authorization: `Bearer ${authToken}` },
    });
    if (res.ok) {
      setList((prev) => prev.filter((item) => item.id !== id));
      if (id === currentDocId) {
        onSelectDoc('q4-budget');
      }
    }
  };

  return (
    <aside
      aria-label="工作簿列表"
      className="w-[272px] sm:w-[288px] shrink-0 bg-white border-r border-slate-200 flex flex-col min-h-0 select-none z-20"
    >
      <div className="h-10 px-3.5 border-b border-slate-200 bg-slate-50/70 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <span className="text-xs font-semibold text-slate-900 truncate">工作簿列表</span>
          <span className="text-[11px] font-mono-tabular text-slate-400">({list.length})</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          data-tip="收起左侧工作簿列表"
          aria-label="收起工作簿列表"
          className="p-1 text-slate-400 hover:text-slate-700 hover:bg-slate-200/60 rounded transition-colors cursor-pointer shrink-0"
        >
          <PanelLeftClose className="w-4 h-4" />
        </button>
      </div>

      {/* Create & Search */}
      <div className="p-2.5 border-b border-slate-200 space-y-2 shrink-0">
        <form onSubmit={handleCreate} className="flex items-center gap-1.5">
          <input
            type="text"
            value={newTitle}
            onChange={(e) => setNewTitle(e.target.value)}
            placeholder="输入新表格名称..."
            className="flex-1 min-w-0 h-8 px-2.5 text-xs bg-white border border-slate-200 rounded-md focus:border-emerald-600 outline-none text-slate-800 placeholder:text-slate-400"
          />
          <button
            type="submit"
            disabled={creating}
            data-tip="创建新的协同工作簿"
            className="h-8 px-2.5 text-xs font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded-md flex items-center gap-1 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>新建</span>
          </button>
        </form>

        <div className="relative">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="筛选工作簿..."
            className="w-full h-7 pl-7 pr-2.5 text-xs bg-slate-50 border border-slate-200 rounded-md focus:bg-white focus:border-emerald-600 outline-none text-slate-700 placeholder:text-slate-400"
          />
        </div>
      </div>

      {/* Workbook List */}
      <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
        {loading && list.length === 0 ? (
          <div className="p-3 space-y-2.5">
            <div className="h-11 bg-slate-100 rounded animate-pulse" />
            <div className="h-11 bg-slate-100 rounded animate-pulse" />
            <div className="h-11 bg-slate-100 rounded animate-pulse" />
          </div>
        ) : filteredList.length === 0 ? (
          <div className="px-4 py-10 text-center text-xs text-slate-400">
            {searchQuery.trim() ? '没有匹配的工作簿' : '暂无工作簿'}
          </div>
        ) : (
          filteredList.map((wb) => {
            const active = wb.id === currentDocId;
            return (
              <div
                key={wb.id}
                onClick={() => onSelectDoc(wb.id)}
                className={`group relative px-3.5 py-2.5 flex items-start justify-between gap-2 cursor-pointer transition-colors ${
                  active
                    ? 'bg-emerald-50/80 border-l-2 border-l-emerald-700'
                    : 'hover:bg-slate-50 border-l-2 border-l-transparent'
                }`}
              >
                <div className="flex items-start gap-2.5 min-w-0">
                  <FileSpreadsheet
                    className={`w-4 h-4 mt-0.5 shrink-0 ${
                      active ? 'text-emerald-700' : 'text-slate-400'
                    }`}
                  />
                  <div className="min-w-0">
                    <div
                      className={`text-xs truncate ${
                        active ? 'text-emerald-900 font-semibold' : 'text-slate-800 font-medium'
                      }`}
                    >
                      {wb.title}
                    </div>
                    <div className="text-[11px] text-slate-500 mt-1 flex items-center gap-1.5 tabular-nums">
                      <span>{wb.sheetCount} 张表</span>
                      <span aria-hidden="true">·</span>
                      <span className="inline-flex items-center gap-0.5">
                        <Users className="w-3 h-3" />
                        {wb.activeUsers} 人在线
                      </span>
                    </div>
                  </div>
                </div>
                {wb.id !== 'q4-budget' && (
                  <button
                    type="button"
                    onClick={(e) => handleDelete(wb.id, e)}
                    data-tip="删除此工作簿"
                    aria-label="删除工作簿"
                    className="opacity-0 group-hover:opacity-100 p-1 text-slate-400 hover:text-red-600 rounded transition-opacity cursor-pointer shrink-0"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            );
          })
        )}
      </div>
    </aside>
  );
};
