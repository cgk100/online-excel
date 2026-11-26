import React, { useEffect, useRef, useState } from 'react';
import { ChevronDown, Lock, MessageSquare, Sigma } from 'lucide-react';
import type { Collaborator } from '../types/spreadsheet';

export type AutoFormulaFn = 'SUM' | 'AVERAGE' | 'COUNT' | 'MAX' | 'MIN';

interface FormulaBarProps {
  addressLabel: string;
  rawValue: string;
  editingCollaborator?: Collaborator;
  lastUpdatedBy?: string;
  lastUpdatedAt?: number;
  activeCellCommentCount?: number;
  readOnlySheet?: boolean;
  onOpenCellComment: () => void;
  onNavigateAddress: (address: string) => void;
  onChangeFormula: (value: string) => void;
  onCommitFormula: (value: string) => void;
  onCancelFormula: () => void;
  onInsertQuickFormula: (template: string) => void;
  onAutoFormula: (fnName?: AutoFormulaFn) => void;
}

const AUTO_FORMULA_OPTIONS: { fn: AutoFormulaFn; label: string }[] = [
  { fn: 'SUM', label: '求和 (SUM)' },
  { fn: 'AVERAGE', label: '平均值 (AVERAGE)' },
  { fn: 'COUNT', label: '数值计数 (COUNT)' },
  { fn: 'MAX', label: '最大值 (MAX)' },
  { fn: 'MIN', label: '最小值 (MIN)' },
];

const FORMULA_TEMPLATES = [
  { label: 'SUM 求和', template: '=SUM(' },
  { label: 'AVERAGE 平均值', template: '=AVERAGE(' },
  { label: 'COUNT 计数', template: '=COUNT(' },
  { label: 'MAX 最大值', template: '=MAX(' },
  { label: 'MIN 最小值', template: '=MIN(' },
  { label: 'IF 条件判断', template: '=IF(' },
  { label: 'COUNTIF 条件计数', template: '=COUNTIF(' },
  { label: 'SUMIF 条件求和', template: '=SUMIF(' },
  { label: 'ROUND 四舍五入', template: '=ROUND(' },
];

function formatEditTime(ts?: number): string {
  if (!ts) return '';
  const d = new Date(ts);
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

export const FormulaBar: React.FC<FormulaBarProps> = ({
  addressLabel,
  rawValue,
  editingCollaborator,
  lastUpdatedBy,
  lastUpdatedAt,
  activeCellCommentCount = 0,
  readOnlySheet = false,
  onOpenCellComment,
  onNavigateAddress,
  onChangeFormula,
  onCommitFormula,
  onCancelFormula,
  onInsertQuickFormula,
  onAutoFormula,
}) => {
  const [addrDraft, setAddrDraft] = useState(addressLabel);
  const [fnOpen, setFnOpen] = useState(false);
  const [autoOpen, setAutoOpen] = useState(false);
  const fnRef = useRef<HTMLDivElement>(null);
  const autoRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    setAddrDraft(addressLabel);
  }, [addressLabel]);

  useEffect(() => {
    function handleOutside(e: MouseEvent) {
      if (fnRef.current && !fnRef.current.contains(e.target as Node)) {
        setFnOpen(false);
      }
      if (autoRef.current && !autoRef.current.contains(e.target as Node)) {
        setAutoOpen(false);
      }
    }
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, []);

  const isLocked = Boolean(editingCollaborator) || readOnlySheet;

  return (
    <div className="h-9 bg-white border-b border-slate-200 px-3 flex items-center gap-2 shrink-0 select-none">
      {/* Name Box */}
      <input
        type="text"
        aria-label="单元格地址"
        data-tip="当前单元格地址，输入如 D5 按回车可快速跳转"
        value={addrDraft}
        onChange={(e) => setAddrDraft(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            onNavigateAddress(addrDraft);
            (e.target as HTMLInputElement).blur();
          } else if (e.key === 'Escape') {
            setAddrDraft(addressLabel);
            (e.target as HTMLInputElement).blur();
          }
        }}
        onBlur={() => setAddrDraft(addressLabel)}
        className="w-24 h-6 px-2 text-xs font-mono-tabular font-medium text-slate-800 bg-white border border-slate-200 hover:border-slate-300 rounded focus:border-[#007A55] outline-none text-center shrink-0 transition-colors"
      />

      <div className="w-px h-4 bg-slate-200 shrink-0" />

      {/* Quick Formula Insert (fx) */}
      <div className="relative shrink-0" ref={fnRef}>
        <button
          type="button"
          aria-disabled={isLocked}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            if (isLocked) return;
            setAutoOpen(false);
            setFnOpen((v) => !v);
          }}
          data-tip={
            isLocked
              ? '插入函数（当前单元格锁定或只读）'
              : '插入常用函数（输入后可一键选推荐范围，或直接点击/拖拽选区）'
          }
          className={`h-6 px-1.5 flex items-center gap-1 rounded text-[13px] italic font-serif font-semibold whitespace-nowrap shrink-0 transition-colors ${
            isLocked
              ? 'text-slate-300 cursor-not-allowed'
              : 'text-slate-500 hover:bg-slate-100 hover:text-[#007A55] cursor-pointer'
          }`}
        >
          <span>fx</span>
        </button>

        {fnOpen && (
          <div className="absolute left-0 mt-1 w-52 bg-white border border-slate-200 rounded-lg shadow-lg py-1 z-50">
            {FORMULA_TEMPLATES.map((item) => (
              <button
                key={item.template}
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  onInsertQuickFormula(item.template);
                  setFnOpen(false);
                }}
                className="w-full px-3 py-1.5 text-left text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
              >
                <span>{item.label}</span>
                <span className="font-mono-tabular text-[11px] text-slate-400">
                  {item.template.slice(1, -1)}
                </span>
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Smart AutoFormula (SUM / AVERAGE / COUNT / MAX / MIN) */}
      <div className="relative flex items-center shrink-0" ref={autoRef}>
        <button
          type="button"
          aria-disabled={isLocked}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            if (isLocked) return;
            setFnOpen(false);
            setAutoOpen(false);
            onAutoFormula('SUM');
          }}
          data-tip={
            isLocked
              ? '自动求和（当前单元格锁定或只读）'
              : '自动求和：智能识别上方/左侧数字或选中区域生成 =SUM()'
          }
          className={`h-6 px-1.5 flex items-center gap-1 rounded-l text-xs font-medium whitespace-nowrap shrink-0 transition-colors ${
            isLocked
              ? 'text-slate-300 cursor-not-allowed'
              : 'text-[#007A55] hover:bg-emerald-50 cursor-pointer'
          }`}
        >
          <Sigma className="w-3.5 h-3.5" />
          <span>求和</span>
        </button>
        <button
          type="button"
          aria-disabled={isLocked}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            if (isLocked) return;
            setFnOpen(false);
            setAutoOpen((v) => !v);
          }}
          data-tip="展开其他自动计算函数（平均值、计数、最大值、最小值）"
          aria-label="自动计算函数选项"
          className={`h-6 px-1 flex items-center rounded-r transition-colors ${
            isLocked
              ? 'text-slate-300 cursor-not-allowed'
              : 'text-[#007A55] hover:bg-emerald-50 cursor-pointer'
          }`}
        >
          <ChevronDown className="w-3 h-3" />
        </button>

        {autoOpen && (
          <div className="absolute left-0 top-full mt-1 w-48 bg-white border border-slate-200 rounded-lg shadow-lg py-1 z-50">
            <div className="px-3 py-1 text-[10px] font-medium text-slate-400 border-b border-slate-100">
              自动识别范围并填入
            </div>
            {AUTO_FORMULA_OPTIONS.map((item) => (
              <button
                key={item.fn}
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  onAutoFormula(item.fn);
                  setAutoOpen(false);
                }}
                className="w-full px-3 py-1.5 text-left text-xs text-slate-700 hover:bg-emerald-50 hover:text-emerald-900 flex items-center justify-between cursor-pointer"
              >
                <span>{item.label}</span>
              </button>
            ))}
          </div>
        )}
      </div>

      <div className="w-px h-4 bg-slate-200 shrink-0" />

      {/* Formula Input */}
      <input
        type="text"
        aria-label="公式或内容编辑栏"
        data-formula-input="true"
        readOnly={isLocked}
        value={editingCollaborator?.editingValue !== undefined ? editingCollaborator.editingValue : rawValue}
        placeholder={
          editingCollaborator
            ? `${editingCollaborator.name} 正在编辑此单元格，已锁定防止覆盖`
            : readOnlySheet
            ? '当前工作表为只读权限（仅可查看内容，不可编辑）'
            : '输入数值、文本，或以 = 开头输入公式（支持点击/拖拽表格选区）'
        }
        onChange={(e) => {
          if (!isLocked) onChangeFormula(e.target.value);
        }}
        onKeyDown={(e) => {
          if (isLocked) return;
          if (e.key === 'Enter') {
            e.preventDefault();
            onCommitFormula(rawValue);
          } else if (e.key === 'Escape') {
            e.preventDefault();
            onCancelFormula();
          }
        }}
        className={`flex-1 h-6 px-2 text-xs font-mono-tabular rounded outline-none min-w-0 ${
          isLocked
            ? 'text-slate-500 bg-slate-50 cursor-not-allowed'
            : 'text-slate-900 bg-transparent focus:bg-slate-50'
        }`}
      />

      {editingCollaborator ? (
        <span
          className="text-xs font-medium whitespace-nowrap shrink-0 flex items-center gap-1"
          style={{ color: editingCollaborator.color }}
        >
          <Lock className="w-3 h-3" />
          <span>{editingCollaborator.name} 正在编辑 · 防覆盖锁定</span>
        </span>
      ) : readOnlySheet ? (
        <span className="text-xs font-medium text-amber-700 whitespace-nowrap shrink-0 flex items-center gap-1">
          <Lock className="w-3 h-3" />
          <span>只读工作表</span>
        </span>
      ) : lastUpdatedBy ? (
        <span className="hidden md:inline text-[11px] text-slate-400 whitespace-nowrap shrink-0 tabular-nums">
          最近由 {lastUpdatedBy} {lastUpdatedAt ? `· ${formatEditTime(lastUpdatedAt)}` : ''} 修改
        </span>
      ) : null}

      <div className="w-px h-4 bg-slate-200 shrink-0" />

      <button
        type="button"
        onClick={onOpenCellComment}
        data-tip="查看、添加或回复当前单元格批注"
        className={`h-6 px-2 rounded text-xs flex items-center gap-1 whitespace-nowrap shrink-0 cursor-pointer transition-colors ${
          activeCellCommentCount > 0
            ? 'text-blue-700 bg-blue-50 hover:bg-blue-100 font-medium'
            : 'text-slate-600 hover:bg-slate-100'
        }`}
      >
        <MessageSquare className="w-3.5 h-3.5" />
        <span>{activeCellCommentCount > 0 ? `批注 ${activeCellCommentCount}` : '批注'}</span>
      </button>
    </div>
  );
};

