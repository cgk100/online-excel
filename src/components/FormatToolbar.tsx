import React, { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownZA,
  ArrowUpAZ,
  Bold,
  Eraser,
  Grid,
  ImagePlus,
  Italic,
  Layers,
  MoveVertical,
  PaintBucket,
  Redo2,
  Search,
  Strikethrough,
  Underline,
  Undo2,
  WrapText,
} from 'lucide-react';
import type { CellStyle, HorizontalAlign, NumberFormatType } from '../types/spreadsheet';

interface FormatToolbarProps {
  activeStyle: CellStyle;
  effectiveNumberFormat: NumberFormatType;
  effectiveDecimals?: number;
  canUndo: boolean;
  canRedo: boolean;
  groupCount: number;
  readOnly?: boolean;
  onUndo: () => void;
  onRedo: () => void;
  onApplyStyle: (patch: Partial<CellStyle>) => void;
  onChangeDecimals: (decimals: number | undefined) => void;
  onStepDecimals: (delta: 1 | -1) => void;
  onClearFormatting: () => void;
  onSortColumn: (direction: 'asc' | 'desc') => void;
  onOpenGroupPopover: () => void;
  onOpenRowHeight: () => void;
  onUploadImage: (file: File) => void;
  onOpenFindReplace: () => void;
}

const TEXT_COLORS = [
  '#0f172a',
  '#475569',
  '#dc2626',
  '#d97706',
  '#059669',
  '#2563eb',
  '#7c3aed',
  '#db2777',
];

const BG_COLORS = [
  '',
  '#f8fafc',
  '#f1f5f9',
  '#ecfdf5',
  '#eff6ff',
  '#fef3c7',
  '#fee2e2',
  '#f3e8ff',
];

export const FormatToolbar: React.FC<FormatToolbarProps> = ({
  activeStyle,
  effectiveNumberFormat,
  effectiveDecimals,
  canUndo,
  canRedo,
  groupCount,
  readOnly = false,
  onUndo,
  onRedo,
  onApplyStyle,
  onChangeDecimals,
  onStepDecimals,
  onClearFormatting,
  onSortColumn,
  onOpenGroupPopover,
  onOpenRowHeight,
  onUploadImage,
  onOpenFindReplace,
}) => {
  const [textColorOpen, setTextColorOpen] = useState(false);
  const [bgColorOpen, setBgColorOpen] = useState(false);
  const toolbarRef = useRef<HTMLDivElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    function handleOutside(e: MouseEvent) {
      if (toolbarRef.current && !toolbarRef.current.contains(e.target as Node)) {
        setTextColorOpen(false);
        setBgColorOpen(false);
      }
    }
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, []);

  const iconBtnClass = (active = false, disabled = false) =>
    `h-7 w-7 flex items-center justify-center rounded text-slate-700 transition-colors shrink-0 ${
      disabled
        ? 'opacity-35 cursor-not-allowed'
        : active
        ? 'bg-[#D4EAE1] text-[#006045] cursor-pointer'
        : 'hover:bg-slate-100 cursor-pointer'
    }`;

  const undoDisabled = readOnly || !canUndo;
  const redoDisabled = readOnly || !canRedo;
  const supportsDecimals =
    effectiveNumberFormat === 'general' ||
    effectiveNumberFormat === 'number' ||
    effectiveNumberFormat === 'currency_cny' ||
    effectiveNumberFormat === 'currency_usd' ||
    effectiveNumberFormat === 'currency_eur' ||
    effectiveNumberFormat === 'percent' ||
    effectiveNumberFormat === 'progress';
  const decDownDisabled =
    readOnly ||
    !supportsDecimals ||
    (effectiveDecimals !== undefined && effectiveDecimals <= 0);
  const decUpDisabled =
    readOnly ||
    !supportsDecimals ||
    (effectiveDecimals !== undefined && effectiveDecimals >= 6);
  const decimalsSelectValue =
    activeStyle.decimals !== undefined
      ? String(activeStyle.decimals)
      : effectiveDecimals !== undefined
      ? String(effectiveDecimals)
      : 'auto';

  return (
    <div
      ref={toolbarRef}
      className="h-10 bg-white border-b border-slate-200 px-3 flex items-center gap-1 overflow-x-auto select-none shrink-0"
    >
      {/* History */}
      <button
        type="button"
        aria-disabled={undoDisabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!undoDisabled) onUndo();
        }}
        data-tip={undoDisabled ? '撤销 (Ctrl+Z) · 暂无可撤销操作' : '撤销上一步操作 (Ctrl+Z)'}
        aria-label="撤销"
        className={iconBtnClass(false, undoDisabled)}
      >
        <Undo2 className="w-3.5 h-3.5" />
      </button>
      <button
        type="button"
        aria-disabled={redoDisabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!redoDisabled) onRedo();
        }}
        data-tip={redoDisabled ? '重做 (Ctrl+Y) · 暂无可重做操作' : '重做已撤销操作 (Ctrl+Y)'}
        aria-label="重做"
        className={iconBtnClass(false, redoDisabled)}
      >
        <Redo2 className="w-3.5 h-3.5" />
      </button>

      <div className="w-px h-4 bg-slate-300 mx-1 shrink-0" />

      {/* Number Format & Decimal Places */}
      <select
        aria-label="数字格式"
        disabled={readOnly}
        data-tip="设置选中单元格的数值显示格式"
        value={effectiveNumberFormat}
        onChange={(e) => {
          const nextFormat = e.target.value as NumberFormatType;
          if (nextFormat === 'general') {
            onApplyStyle({ numberFormat: 'general', decimals: undefined });
          } else {
            onApplyStyle({ numberFormat: nextFormat });
          }
        }}
        className="h-7 px-2 text-xs bg-white border border-slate-200 rounded text-slate-700 outline-none hover:border-slate-300 cursor-pointer shrink-0 disabled:opacity-45 disabled:cursor-not-allowed"
      >
        <option value="general">常规</option>
        <option value="number">数值 (0.00)</option>
        <option value="currency_cny">人民币 (¥)</option>
        <option value="currency_usd">美元 ($)</option>
        <option value="currency_eur">欧元 (€)</option>
        <option value="percent">百分比 (%)</option>
        <option value="progress">进度条</option>
        <option value="date">日期</option>
        <option value="boolean">布尔值</option>
        <option value="text">纯文本</option>
      </select>

      <select
        aria-label="小数位数"
        disabled={readOnly || !supportsDecimals}
        data-tip={
          supportsDecimals
            ? '设置小数点后保留位数（0–6 位）'
            : '当前格式不支持设置小数位数'
        }
        value={decimalsSelectValue}
        onChange={(e) => {
          const v = e.target.value;
          onChangeDecimals(v === 'auto' ? undefined : Number(v));
        }}
        className="h-7 px-1.5 text-xs bg-white border border-slate-200 rounded text-slate-700 outline-none hover:border-slate-300 cursor-pointer shrink-0 disabled:opacity-45 disabled:cursor-not-allowed"
      >
        <option value="auto">小数: 自动</option>
        <option value="0">0 位小数</option>
        <option value="1">1 位小数</option>
        <option value="2">2 位小数</option>
        <option value="3">3 位小数</option>
        <option value="4">4 位小数</option>
        <option value="5">5 位小数</option>
        <option value="6">6 位小数</option>
      </select>

      <button
        type="button"
        aria-disabled={decDownDisabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!decDownDisabled) onStepDecimals(-1);
        }}
        data-tip="减少小数位数（最少 0 位）"
        aria-label="减少小数位数"
        className={iconBtnClass(false, decDownDisabled)}
      >
        <svg viewBox="0 0 18 16" className="w-4 h-3.5" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round">
          <text x="1" y="9" fontSize="7.5" fontWeight="600" fill="currentColor" stroke="none" fontFamily="ui-monospace, monospace">.00</text>
          <path d="M13.5 13H4.5M4.5 13l2.2-1.8M4.5 13l2.2 1.8" />
        </svg>
      </button>

      <button
        type="button"
        aria-disabled={decUpDisabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!decUpDisabled) onStepDecimals(1);
        }}
        data-tip="增加小数位数（最多 6 位）"
        aria-label="增加小数位数"
        className={iconBtnClass(false, decUpDisabled)}
      >
        <svg viewBox="0 0 18 16" className="w-4 h-3.5" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round">
          <text x="2.5" y="9" fontSize="7.5" fontWeight="600" fill="currentColor" stroke="none" fontFamily="ui-monospace, monospace">.0</text>
          <path d="M4.5 13h9M13.5 13l-2.2-1.8M13.5 13l-2.2 1.8" />
        </svg>
      </button>

      <div className="w-px h-4 bg-slate-300 mx-1 shrink-0" />

      {/* Font Styles */}
      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onApplyStyle({ bold: !activeStyle.bold });
        }}
        data-tip="字体加粗 (Ctrl+B)"
        aria-label="加粗"
        className={iconBtnClass(Boolean(activeStyle.bold), readOnly)}
      >
        <Bold className="w-3.5 h-3.5" />
      </button>
      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onApplyStyle({ italic: !activeStyle.italic });
        }}
        data-tip="字体斜体 (Ctrl+I)"
        aria-label="斜体"
        className={iconBtnClass(Boolean(activeStyle.italic), readOnly)}
      >
        <Italic className="w-3.5 h-3.5" />
      </button>
      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onApplyStyle({ underline: !activeStyle.underline });
        }}
        data-tip="文字下划线 (Ctrl+U)"
        aria-label="下划线"
        className={iconBtnClass(Boolean(activeStyle.underline), readOnly)}
      >
        <Underline className="w-3.5 h-3.5" />
      </button>
      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onApplyStyle({ strikethrough: !activeStyle.strikethrough });
        }}
        data-tip="文字删除线"
        aria-label="删除线"
        className={iconBtnClass(Boolean(activeStyle.strikethrough), readOnly)}
      >
        <Strikethrough className="w-3.5 h-3.5" />
      </button>

      {/* Text Color */}
      <div className="relative shrink-0">
        <button
          type="button"
          aria-disabled={readOnly}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            if (readOnly) return;
            setTextColorOpen((v) => !v);
            setBgColorOpen(false);
          }}
          data-tip="设置文字颜色"
          aria-label="文字颜色"
          className={iconBtnClass(textColorOpen, readOnly)}
        >
          <span className="flex flex-col items-center leading-none">
            <span className="text-[12px] font-bold text-slate-800 leading-none">A</span>
            <span
              className="w-3.5 h-[3px] rounded-full mt-0.5"
              style={{ backgroundColor: activeStyle.color || '#0f172a' }}
            />
          </span>
        </button>
        {textColorOpen && (
          <div className="fixed mt-1 p-2 bg-white border border-slate-200 rounded-lg shadow-lg grid grid-cols-4 gap-1.5 z-50">
            {TEXT_COLORS.map((c) => (
              <button
                key={c}
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  onApplyStyle({ color: c });
                  setTextColorOpen(false);
                }}
                style={{ backgroundColor: c }}
                className="w-5 h-5 rounded border border-slate-200 hover:scale-110 transition-transform cursor-pointer"
                data-tip={`文字色 ${c}`}
              />
            ))}
          </div>
        )}
      </div>

      {/* Fill Background Color */}
      <div className="relative shrink-0">
        <button
          type="button"
          aria-disabled={readOnly}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            if (readOnly) return;
            setBgColorOpen((v) => !v);
            setTextColorOpen(false);
          }}
          data-tip="设置单元格背景填充色"
          aria-label="单元格填充色"
          className={iconBtnClass(bgColorOpen, readOnly)}
        >
          <span className="flex flex-col items-center">
            <PaintBucket className="w-3.5 h-3.5" />
            <span
              className="w-3.5 h-0.5 rounded-full mt-0.5 border border-slate-300"
              style={{ backgroundColor: activeStyle.bgColor || '#ffffff' }}
            />
          </span>
        </button>
        {bgColorOpen && (
          <div className="fixed mt-1 p-2 bg-white border border-slate-200 rounded-lg shadow-lg grid grid-cols-4 gap-1.5 z-50">
            {BG_COLORS.map((c, idx) => (
              <button
                key={idx}
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => {
                  onApplyStyle({ bgColor: c || undefined });
                  setBgColorOpen(false);
                }}
                style={{ backgroundColor: c || '#ffffff' }}
                className="w-5 h-5 rounded border border-slate-300 hover:scale-110 transition-transform cursor-pointer flex items-center justify-center text-[10px] text-slate-400"
                data-tip={c ? `背景色 ${c}` : '清除背景填充'}
              >
                {!c ? '×' : ''}
              </button>
            ))}
          </div>
        )}
      </div>

      <div className="w-px h-4 bg-slate-300 mx-1 shrink-0" />

      {/* Alignment */}
      {(['left', 'center', 'right'] as HorizontalAlign[]).map((align) => {
        const Icon = align === 'left' ? AlignLeft : align === 'center' ? AlignCenter : AlignRight;
        const label =
          align === 'left' ? '内容左对齐' : align === 'center' ? '内容水平居中' : '内容右对齐';
        return (
          <button
            key={align}
            type="button"
            aria-disabled={readOnly}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              if (!readOnly) onApplyStyle({ align });
            }}
            data-tip={label}
            aria-label={label}
            className={iconBtnClass(activeStyle.align === align, readOnly)}
          >
            <Icon className="w-3.5 h-3.5" />
          </button>
        );
      })}

      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onApplyStyle({ wrapText: activeStyle.wrapText === false });
        }}
        data-tip={activeStyle.wrapText !== false ? '自动换行（已开启，点击关闭）' : '自动换行（点击开启）'}
        aria-label="自动换行"
        className={iconBtnClass(activeStyle.wrapText !== false, readOnly)}
      >
        <WrapText className="w-3.5 h-3.5" />
      </button>

      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onApplyStyle({ borderAll: !activeStyle.borderAll });
        }}
        data-tip="显示或隐藏单元格边框"
        aria-label="切换边框"
        className={iconBtnClass(Boolean(activeStyle.borderAll), readOnly)}
      >
        <Grid className="w-3.5 h-3.5" />
      </button>

      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onClearFormatting();
        }}
        data-tip="清除选中单元格的字体、颜色与边框格式"
        aria-label="清除格式"
        className={iconBtnClass(false, readOnly)}
      >
        <Eraser className="w-3.5 h-3.5" />
      </button>

      <div className="w-px h-4 bg-slate-300 mx-1 shrink-0" />

      {/* Sort & Group & Find */}
      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onSortColumn('asc');
        }}
        data-tip="按当前选中列升序排列 (A→Z / 从小到大)"
        className={`h-7 px-2 flex items-center gap-1 rounded text-xs text-slate-700 transition-colors whitespace-nowrap shrink-0 ${
          readOnly ? 'opacity-35 cursor-not-allowed' : 'hover:bg-slate-200/70 cursor-pointer'
        }`}
      >
        <ArrowUpAZ className="w-3.5 h-3.5" />
        <span>升序</span>
      </button>
      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onSortColumn('desc');
        }}
        data-tip="按当前选中列降序排列 (Z→A / 从大到小)"
        className={`h-7 px-2 flex items-center gap-1 rounded text-xs text-slate-700 transition-colors whitespace-nowrap shrink-0 ${
          readOnly ? 'opacity-35 cursor-not-allowed' : 'hover:bg-slate-200/70 cursor-pointer'
        }`}
      >
        <ArrowDownZA className="w-3.5 h-3.5" />
        <span>降序</span>
      </button>

      <button
        type="button"
        aria-disabled={readOnly}
        onClick={() => {
          if (!readOnly) onOpenGroupPopover();
        }}
        data-tip="按字段分组，支持多级分组折叠与小计汇总"
        className={`h-7 px-2 flex items-center gap-1 rounded text-xs transition-colors whitespace-nowrap shrink-0 ${
          readOnly
            ? 'opacity-35 cursor-not-allowed text-slate-700'
            : groupCount > 0
            ? 'bg-emerald-100 text-emerald-800 font-medium cursor-pointer'
            : 'text-slate-700 hover:bg-slate-200/70 cursor-pointer'
        }`}
      >
        <Layers className="w-3.5 h-3.5" />
        <span>{groupCount > 0 ? `分组 (${groupCount})` : '分组'}</span>
      </button>

      <button
        type="button"
        aria-disabled={readOnly}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => {
          if (!readOnly) onOpenRowHeight();
        }}
        data-tip="设置选中行高（选择单行或多行后支持批量修改）"
        className={`h-7 px-2 flex items-center gap-1 rounded text-xs text-slate-700 transition-colors whitespace-nowrap shrink-0 ${
          readOnly ? 'opacity-35 cursor-not-allowed' : 'hover:bg-slate-200/70 cursor-pointer'
        }`}
      >
        <MoveVertical className="w-3.5 h-3.5" />
        <span>行高</span>
      </button>

      <input
        ref={imageInputRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/gif"
        className="hidden"
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) {
            onUploadImage(file);
            e.target.value = '';
          }
        }}
      />

      <button
        type="button"
        aria-disabled={readOnly}
        onClick={() => {
          if (!readOnly) imageInputRef.current?.click();
        }}
        data-tip="上传图片到当前单元格（也支持拖拽图片或 Ctrl+V 粘贴）"
        className={`h-7 px-2 flex items-center gap-1 rounded text-xs text-slate-700 transition-colors whitespace-nowrap shrink-0 ${
          readOnly ? 'opacity-35 cursor-not-allowed' : 'hover:bg-slate-200/70 cursor-pointer'
        }`}
      >
        <ImagePlus className="w-3.5 h-3.5" />
        <span>上传图片</span>
      </button>

      <button
        type="button"
        onClick={onOpenFindReplace}
        data-tip="查找与替换单元格内容 (Ctrl+F)"
        className="h-7 px-2 flex items-center gap-1 rounded text-xs text-slate-700 hover:bg-slate-200/70 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
      >
        <Search className="w-3.5 h-3.5" />
        <span>查找替换</span>
      </button>
    </div>
  );
};
