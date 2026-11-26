import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDownZA,
  ArrowUpAZ,
  Calendar,
  Check,
  CheckSquare,
  ChevronRight,
  CircleChevronDown,
  CircleDollarSign,
  FunctionSquare,
  Gauge,
  Hash,
  Image as ImageIcon,
  Link2,
  ListChecks,
  ListOrdered,
  Mail,
  MapPin,
  Percent,
  Phone,
  Plus,
  ScanBarcode,
  Search,
  Sparkles,
  Type,
  User,
  X,
} from 'lucide-react';
import type { ColumnDataType, ColumnSchema } from '../types/spreadsheet';
import { colIndexToLetter, formatDisplayValue } from '../engine/formula';

export interface FieldTypeMeta {
  type: ColumnDataType;
  label: string;
  group: '基础' | '业务';
  keywords: string;
  hasConfig?: boolean;
}

export const FIELD_TYPE_META: FieldTypeMeta[] = [
  // 基础
  { type: 'general', label: '常规 (自动)', group: '基础', keywords: 'general auto 自动' },
  { type: 'text', label: '文本', group: '基础', keywords: 'text string 文本 字符串' },
  { type: 'select', label: '单选', group: '基础', keywords: 'select single 单选 下拉', hasConfig: true },
  { type: 'multi_select', label: '多选', group: '基础', keywords: 'multi select tag 多选 标签', hasConfig: true },
  { type: 'person', label: '人员', group: '基础', keywords: 'person user member 人员 负责人', hasConfig: true },
  { type: 'date', label: '日期', group: '基础', keywords: 'date time 日期' },
  { type: 'number', label: '数字', group: '基础', keywords: 'number float int 数字 数值', hasConfig: true },
  { type: 'percent', label: '百分比', group: '基础', keywords: 'percent 百分比', hasConfig: true },
  { type: 'boolean', label: '复选框', group: '基础', keywords: 'boolean checkbox 复选框 布尔' },
  { type: 'url', label: '超链接', group: '基础', keywords: 'url link 超链接 网址' },
  { type: 'formula', label: '公式', group: '基础', keywords: 'formula fx 公式 函数' },

  // 业务
  { type: 'auto_number', label: '自动编号', group: '业务', keywords: 'auto number id 自动编号 序号', hasConfig: true },
  { type: 'phone', label: '电话号码', group: '业务', keywords: 'phone tel mobile 电话号码 手机' },
  { type: 'email', label: 'Email', group: '业务', keywords: 'email mail 邮箱' },
  { type: 'location', label: '地理位置', group: '业务', keywords: 'location geo address 地理位置 地址' },
  { type: 'barcode', label: '条码', group: '业务', keywords: 'barcode sku qr 条码 二维码' },
  { type: 'progress', label: '进度', group: '业务', keywords: 'progress bar 进度条 完成率' },
  { type: 'image', label: '图片', group: '业务', keywords: 'image photo pic 图片 附件 照片' },
  { type: 'currency_cny', label: '货币', group: '业务', keywords: 'currency money 货币 人民币 美元 欧元', hasConfig: true },
];

export function isCurrencyType(type?: ColumnDataType): boolean {
  return type === 'currency_cny' || type === 'currency_usd' || type === 'currency_eur';
}

export function getColumnTypeLabel(type?: ColumnDataType): string {
  if (type === 'currency_usd') return '货币 ($)';
  if (type === 'currency_eur') return '货币 (€)';
  if (type === 'currency_cny') return '货币 (¥)';
  return FIELD_TYPE_META.find((m) => m.type === (type || 'general'))?.label || '常规';
}

export const ColumnTypeIcon: React.FC<{
  type?: ColumnDataType;
  className?: string;
}> = ({ type = 'general', className = 'w-3.5 h-3.5' }) => {
  switch (type) {
    case 'text':
      return <Type className={className} />;
    case 'select':
      return <CircleChevronDown className={className} />;
    case 'multi_select':
      return <ListChecks className={className} />;
    case 'person':
      return <User className={className} />;
    case 'date':
      return <Calendar className={className} />;
    case 'number':
      return <Hash className={className} />;
    case 'percent':
      return <Percent className={className} />;
    case 'boolean':
      return <CheckSquare className={className} />;
    case 'url':
      return <Link2 className={className} />;
    case 'formula':
      return <FunctionSquare className={className} />;
    case 'auto_number':
      return <ListOrdered className={className} />;
    case 'phone':
      return <Phone className={className} />;
    case 'email':
      return <Mail className={className} />;
    case 'location':
      return <MapPin className={className} />;
    case 'barcode':
      return <ScanBarcode className={className} />;
    case 'progress':
      return <Gauge className={className} />;
    case 'image':
      return <ImageIcon className={className} />;
    case 'currency_cny':
    case 'currency_usd':
    case 'currency_eur':
      return <CircleDollarSign className={className} />;
    case 'general':
    default:
      return <Sparkles className={className} />;
  }
};

interface ColumnTypeMenuProps {
  col: number;
  x: number;
  y: number;
  currentSchema?: ColumnSchema;
  collaboratorNames: string[];
  canSort?: boolean;
  currentSortDirection?: 'asc' | 'desc' | null;
  onSortColumn?: (col: number, direction: 'asc' | 'desc') => void;
  onSelectSchema: (col: number, schema: ColumnSchema) => void;
  onGenerateAutoNumbers: (col: number, prefix: string, digits: number) => void;
  onClose: () => void;
}

export const ColumnTypeMenu: React.FC<ColumnTypeMenuProps> = ({
  col,
  x,
  y,
  currentSchema,
  collaboratorNames,
  canSort = true,
  currentSortDirection = null,
  onSortColumn,
  onSelectSchema,
  onGenerateAutoNumbers,
  onClose,
}) => {
  const menuRef = useRef<HTMLDivElement>(null);
  const currentType: ColumnDataType = currentSchema?.type || 'general';
  const normalizedSelectedType: ColumnDataType = isCurrencyType(currentType)
    ? 'currency_cny'
    : currentType;

  const [search, setSearch] = useState('');
  const [titleDraft, setTitleDraft] = useState(currentSchema?.title ?? '');
  const [options, setOptions] = useState<string[]>(() => {
    if (currentSchema?.options && currentSchema.options.length > 0) {
      return currentSchema.options;
    }
    if (currentType === 'person') {
      return Array.from(new Set([...collaboratorNames, '林致远', '陈思琪', '周明轩', '张若琳']));
    }
    return ['正常', '需关注', '已完成'];
  });
  const [newOptionInput, setNewOptionInput] = useState('');
  const [autoPrefix, setAutoPrefix] = useState(currentSchema?.autoPrefix ?? 'NO-');
  const [autoDigits, setAutoDigits] = useState(currentSchema?.autoDigits ?? 3);
  const [decimalsDraft, setDecimalsDraft] = useState<number | undefined>(
    currentSchema?.decimals
  );
  const [activeSubPanel, setActiveSubPanel] = useState<ColumnDataType | null>(() => {
    if (
      currentType === 'select' ||
      currentType === 'multi_select' ||
      currentType === 'person' ||
      currentType === 'auto_number' ||
      currentType === 'number' ||
      currentType === 'percent' ||
      isCurrencyType(currentType)
    ) {
      return isCurrencyType(currentType) ? 'currency_cny' : currentType;
    }
    return null;
  });

  const normalizedTitle = titleDraft.trim() || undefined;

  const commitTitleIfChanged = () => {
    const clean = titleDraft.trim() || undefined;
    const prevClean = currentSchema?.title?.trim() || undefined;
    if (clean !== prevClean) {
      onSelectSchema(col, {
        ...(currentSchema || { type: currentType }),
        type: currentType,
        title: clean,
      });
    }
  };

  const commitTitleRef = useRef(commitTitleIfChanged);
  commitTitleRef.current = commitTitleIfChanged;

  useEffect(() => {
    function handleOutside(e: MouseEvent) {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        commitTitleRef.current();
        onClose();
      }
    }
    function handleEsc(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        commitTitleRef.current();
        onClose();
      }
    }
    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [onClose]);

  const filteredMeta = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return FIELD_TYPE_META;
    return FIELD_TYPE_META.filter(
      (item) =>
        item.label.toLowerCase().includes(q) ||
        item.keywords.toLowerCase().includes(q)
    );
  }, [search]);

  const basicItems = filteredMeta.filter((m) => m.group === '基础');
  const businessItems = filteredMeta.filter((m) => m.group === '业务');

  const panelWidth = activeSubPanel ? 472 : 244;
  const left = Math.max(8, Math.min(x, window.innerWidth - panelWidth - 12));
  const top = Math.max(8, Math.min(y, window.innerHeight - 480));

  const handlePickType = (meta: FieldTypeMeta) => {
    if (meta.type === 'select' || meta.type === 'multi_select') {
      const nextOpts = options.length > 0 ? options : ['选项一', '选项二', '选项三'];
      setOptions(nextOpts);
      setActiveSubPanel(meta.type);
      onSelectSchema(col, { type: meta.type, title: normalizedTitle, options: nextOpts });
      return;
    }
    if (meta.type === 'person') {
      const merged = Array.from(new Set([...options, ...collaboratorNames])).filter(Boolean);
      const nextOpts = merged.length > 0 ? merged : ['林致远', '陈思琪', '周明轩'];
      setOptions(nextOpts);
      setActiveSubPanel('person');
      onSelectSchema(col, { type: 'person', title: normalizedTitle, options: nextOpts });
      return;
    }
    if (meta.type === 'auto_number') {
      setActiveSubPanel('auto_number');
      onSelectSchema(col, {
        type: 'auto_number',
        title: normalizedTitle,
        autoPrefix,
        autoDigits,
      });
      return;
    }
    if (meta.type === 'number' || meta.type === 'percent') {
      setActiveSubPanel(meta.type);
      const nextDecimals = currentType === meta.type ? decimalsDraft : undefined;
      setDecimalsDraft(nextDecimals);
      onSelectSchema(col, {
        type: meta.type,
        title: normalizedTitle,
        decimals: nextDecimals,
      });
      return;
    }
    if (meta.type === 'currency_cny') {
      setActiveSubPanel('currency_cny');
      const targetCurrency: ColumnDataType = isCurrencyType(currentType)
        ? currentType
        : 'currency_cny';
      const nextDecimals = isCurrencyType(currentType) ? decimalsDraft : undefined;
      setDecimalsDraft(nextDecimals);
      onSelectSchema(col, {
        type: targetCurrency,
        title: normalizedTitle,
        decimals: nextDecimals,
      });
      return;
    }

    setActiveSubPanel(null);
    onSelectSchema(col, { type: meta.type, title: normalizedTitle });
    onClose();
  };

  const handleAddOption = () => {
    const val = newOptionInput.trim();
    if (!val || options.includes(val)) {
      setNewOptionInput('');
      return;
    }
    const next = [...options, val];
    setOptions(next);
    setNewOptionInput('');
    if (activeSubPanel === 'select' || activeSubPanel === 'multi_select' || activeSubPanel === 'person') {
      onSelectSchema(col, { type: activeSubPanel, title: normalizedTitle, options: next });
    }
  };

  const handleRemoveOption = (opt: string) => {
    const next = options.filter((o) => o !== opt);
    setOptions(next);
    if (activeSubPanel === 'select' || activeSubPanel === 'multi_select' || activeSubPanel === 'person') {
      onSelectSchema(col, { type: activeSubPanel, title: normalizedTitle, options: next });
    }
  };

  return (
    <div
      ref={menuRef}
      style={{ left, top }}
      className="fixed bg-white border border-slate-200 rounded-xl shadow-2xl z-50 select-none flex overflow-hidden"
      onMouseDown={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
      onKeyDown={(e) => e.stopPropagation()}
    >
      {/* Left: Search + Grouped Field Type List */}
      <div className="w-[244px] flex flex-col max-h-[468px]">
        {/* Column Header Title + Sort Controls */}
        <div className="px-3 pt-2.5 pb-2 border-b border-slate-100 bg-slate-50/70">
          <div className="flex items-center justify-between text-[11px] font-medium text-slate-600 mb-1.5">
            <span>第 {colIndexToLetter(col)} 列表头配置</span>
            <button
              type="button"
              onClick={() => {
                commitTitleIfChanged();
                onClose();
              }}
              className="text-slate-400 hover:text-slate-700 cursor-pointer"
              data-tip="关闭表头配置"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
          <input
            type="text"
            value={titleDraft}
            onChange={(e) => setTitleDraft(e.target.value)}
            onBlur={commitTitleIfChanged}
            onKeyDown={(e) => {
              e.stopPropagation();
              if (e.key === 'Enter') {
                commitTitleIfChanged();
                (e.target as HTMLInputElement).blur();
              }
            }}
            placeholder={`表头名称（默认 ${colIndexToLetter(col)}）`}
            className="w-full h-7 px-2 text-xs font-medium text-slate-900 bg-white border border-slate-200 rounded focus:border-blue-600 outline-none select-text"
          />
          {canSort && onSortColumn && (
            <div className="grid grid-cols-2 gap-1.5 mt-2">
              <button
                type="button"
                onClick={() => {
                  commitTitleIfChanged();
                  onSortColumn(col, 'asc');
                  onClose();
                }}
                data-tip="按此列升序排列"
                className={`h-7 px-2 rounded border text-xs flex items-center justify-center gap-1 transition-colors cursor-pointer ${
                  currentSortDirection === 'asc'
                    ? 'bg-emerald-50 border-emerald-600 text-emerald-800 font-medium'
                    : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                }`}
              >
                <ArrowUpAZ className="w-3.5 h-3.5" />
                <span>升序排列</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  commitTitleIfChanged();
                  onSortColumn(col, 'desc');
                  onClose();
                }}
                data-tip="按此列降序排列"
                className={`h-7 px-2 rounded border text-xs flex items-center justify-center gap-1 transition-colors cursor-pointer ${
                  currentSortDirection === 'desc'
                    ? 'bg-emerald-50 border-emerald-600 text-emerald-800 font-medium'
                    : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                }`}
              >
                <ArrowDownZA className="w-3.5 h-3.5" />
                <span>降序排列</span>
              </button>
            </div>
          )}
        </div>

        {/* Search Input (Reference Image Style) */}
        <div className="px-3 py-2 border-b border-slate-100 flex items-center gap-2">
          <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          <input
            type="text"
            autoFocus
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="搜索"
            className="w-full text-xs text-slate-800 placeholder:text-slate-400 outline-none bg-transparent"
          />
          {search && (
            <button
              type="button"
              onClick={() => setSearch('')}
              data-tip="清空搜索关键词"
              className="text-slate-400 hover:text-slate-600 cursor-pointer"
            >
              <X className="w-3 h-3" />
            </button>
          )}
        </div>

        {/* Grouped List */}
        <div className="flex-1 overflow-y-auto px-1.5 py-1.5 space-y-2">
          {basicItems.length > 0 && (
            <div>
              <div className="px-2.5 py-1 text-[11px] font-medium text-slate-400">
                基础
              </div>
              <div className="space-y-0.5">
                {basicItems.map((item) => {
                  const isSelected = normalizedSelectedType === item.type;
                  const isPanelOpen = activeSubPanel === item.type;
                  return (
                    <button
                      key={item.type}
                      type="button"
                      onClick={() => handlePickType(item)}
                      className={`w-full px-2.5 py-1.5 rounded-md text-left text-[13px] flex items-center justify-between transition-colors cursor-pointer ${
                        isPanelOpen
                          ? 'bg-slate-100 text-slate-900 font-medium'
                          : isSelected
                          ? 'bg-blue-50/70 text-slate-900 font-medium'
                          : 'text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <span className="flex items-center gap-2.5">
                        <ColumnTypeIcon
                          type={item.type}
                          className={`w-4 h-4 ${
                            isSelected ? 'text-blue-600' : 'text-slate-500'
                          }`}
                        />
                        <span>{item.label}</span>
                      </span>
                      <span className="flex items-center gap-1">
                        {isSelected && <Check className="w-3.5 h-3.5 text-blue-600" />}
                        {item.hasConfig && (
                          <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                        )}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {businessItems.length > 0 && (
            <div>
              <div className="px-2.5 py-1 text-[11px] font-medium text-slate-400">
                业务
              </div>
              <div className="space-y-0.5">
                {businessItems.map((item) => {
                  const isSelected = normalizedSelectedType === item.type;
                  const isPanelOpen = activeSubPanel === item.type;
                  return (
                    <button
                      key={item.type}
                      type="button"
                      onClick={() => handlePickType(item)}
                      className={`w-full px-2.5 py-1.5 rounded-md text-left text-[13px] flex items-center justify-between transition-colors cursor-pointer ${
                        isPanelOpen
                          ? 'bg-slate-100 text-slate-900 font-medium'
                          : isSelected
                          ? 'bg-blue-50/70 text-slate-900 font-medium'
                          : 'text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <span className="flex items-center gap-2.5">
                        <ColumnTypeIcon
                          type={item.type}
                          className={`w-4 h-4 ${
                            isSelected ? 'text-blue-600' : 'text-slate-500'
                          }`}
                        />
                        <span>{item.label}</span>
                      </span>
                      <span className="flex items-center gap-1">
                        {isSelected && <Check className="w-3.5 h-3.5 text-blue-600" />}
                        {item.hasConfig && (
                          <ChevronRight className="w-3.5 h-3.5 text-slate-400" />
                        )}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {basicItems.length === 0 && businessItems.length === 0 && (
            <div className="py-8 text-center text-xs text-slate-400">
              未找到匹配的字段类型
            </div>
          )}
        </div>
      </div>

      {/* Right Sub-Configuration Panel (For Select / Multi-Select / Person / AutoNumber / Currency) */}
      {activeSubPanel && (
        <div className="w-[228px] border-l border-slate-200 bg-slate-50/60 p-3 flex flex-col justify-between max-h-[468px]">
          {(activeSubPanel === 'select' ||
            activeSubPanel === 'multi_select' ||
            activeSubPanel === 'person') && (
            <div className="flex flex-col flex-1 min-h-0">
              <div className="text-xs font-semibold text-slate-800 mb-1">
                {activeSubPanel === 'person'
                  ? '成员名单配置'
                  : activeSubPanel === 'multi_select'
                  ? '多选标签配置'
                  : '单选选项配置'}
              </div>
              <p className="text-[11px] text-slate-500 mb-2.5">
                {activeSubPanel === 'person'
                  ? '编辑可选负责人（自动包含当前在线协作者）'
                  : '添加或移除下拉可选值'}
              </p>

              <div className="flex items-center gap-1.5 mb-2">
                <input
                  type="text"
                  value={newOptionInput}
                  onChange={(e) => setNewOptionInput(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      handleAddOption();
                    }
                  }}
                  placeholder={activeSubPanel === 'person' ? '添加成员姓名...' : '输入新选项...'}
                  className="flex-1 h-7 px-2 text-xs bg-white border border-slate-200 rounded focus:border-blue-600 outline-none"
                />
                <button
                  type="button"
                  onClick={handleAddOption}
                  className="h-7 w-7 flex items-center justify-center bg-slate-900 text-white rounded hover:bg-slate-800 shrink-0 cursor-pointer"
                  data-tip="添加新选项"
                >
                  <Plus className="w-3.5 h-3.5" />
                </button>
              </div>

              <div className="flex-1 overflow-y-auto space-y-1 pr-0.5">
                {options.map((opt) => (
                  <div
                    key={opt}
                    className="h-7 px-2 bg-white border border-slate-200 rounded flex items-center justify-between text-xs text-slate-700"
                  >
                    <span className="truncate">{opt}</span>
                    <button
                      type="button"
                      onClick={() => handleRemoveOption(opt)}
                      data-tip="移除此选项"
                      className="text-slate-400 hover:text-red-600 cursor-pointer ml-1"
                    >
                      <X className="w-3 h-3" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}

          {(activeSubPanel === 'number' ||
            activeSubPanel === 'percent' ||
            activeSubPanel === 'currency_cny') && (
            <div className="space-y-3">
              {activeSubPanel === 'currency_cny' && (
                <div>
                  <div className="text-xs font-semibold text-slate-800 mb-1">货币币种设置</div>
                  <p className="text-[11px] text-slate-500 mb-2">选择该列显示的货币符号</p>
                  <div className="space-y-1.5">
                    {[
                      { type: 'currency_cny' as ColumnDataType, label: '人民币 (¥ CNY)' },
                      { type: 'currency_usd' as ColumnDataType, label: '美元 ($ USD)' },
                      { type: 'currency_eur' as ColumnDataType, label: '欧元 (€ EUR)' },
                    ].map((cur) => {
                      const active = currentType === cur.type;
                      return (
                        <button
                          key={cur.type}
                          type="button"
                          onClick={() =>
                            onSelectSchema(col, {
                              type: cur.type,
                              title: normalizedTitle,
                              decimals: decimalsDraft,
                            })
                          }
                          className={`w-full px-2.5 py-1.5 text-xs rounded border flex items-center justify-between cursor-pointer transition-colors ${
                            active
                              ? 'bg-blue-50 border-blue-600 text-blue-800 font-medium'
                              : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-50'
                          }`}
                        >
                          <span>{cur.label}</span>
                          {active && <Check className="w-3.5 h-3.5 text-blue-600" />}
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}

              <div>
                <div className="text-xs font-semibold text-slate-800 mb-1">
                  {activeSubPanel === 'percent'
                    ? '百分比小数位数'
                    : activeSubPanel === 'currency_cny'
                    ? '小数位数'
                    : '数字小数位数'}
                </div>
                <p className="text-[11px] text-slate-500 mb-2">
                  预览：
                  <span className="font-mono-tabular font-semibold text-slate-800 ml-1">
                    {formatDisplayValue(
                      activeSubPanel === 'percent' ? 0.756789 : 1234.56789,
                      activeSubPanel === 'currency_cny'
                        ? isCurrencyType(currentType)
                          ? (currentType as 'currency_cny' | 'currency_usd' | 'currency_eur')
                          : 'currency_cny'
                        : activeSubPanel,
                      decimalsDraft
                    )}
                  </span>
                </p>
                <div className="grid grid-cols-4 gap-1.5">
                  {[
                    { value: undefined as number | undefined, label: '默认' },
                    { value: 0, label: '0 位' },
                    { value: 1, label: '1 位' },
                    { value: 2, label: '2 位' },
                    { value: 3, label: '3 位' },
                    { value: 4, label: '4 位' },
                    { value: 5, label: '5 位' },
                    { value: 6, label: '6 位' },
                  ].map((opt) => {
                    const isActive = decimalsDraft === opt.value;
                    const targetType: ColumnDataType =
                      activeSubPanel === 'currency_cny'
                        ? isCurrencyType(currentType)
                          ? currentType
                          : 'currency_cny'
                        : activeSubPanel;
                    return (
                      <button
                        key={opt.label}
                        type="button"
                        onClick={() => {
                          setDecimalsDraft(opt.value);
                          onSelectSchema(col, {
                            type: targetType,
                            title: normalizedTitle,
                            decimals: opt.value,
                          });
                        }}
                        data-tip={
                          opt.value === undefined
                            ? `恢复默认小数位（${activeSubPanel === 'percent' ? '1' : '2'} 位）`
                            : `保留小数点后 ${opt.value} 位`
                        }
                        className={`h-7 px-1 text-[11px] rounded border transition-colors cursor-pointer ${
                          isActive
                            ? 'bg-blue-50 border-blue-600 text-blue-800 font-semibold'
                            : 'bg-white border-slate-200 text-slate-700 hover:bg-slate-100'
                        }`}
                      >
                        {opt.label}
                      </button>
                    );
                  })}
                </div>
              </div>
            </div>
          )}

          {activeSubPanel === 'auto_number' && (
            <div>
              <div className="text-xs font-semibold text-slate-800 mb-1">自动编号规则</div>
              <p className="text-[11px] text-slate-500 mb-3">
                预览：<span className="font-mono-tabular font-semibold text-slate-800">{autoPrefix}{String(1).padStart(autoDigits, '0')}</span>
              </p>

              <div className="space-y-2.5">
                <div>
                  <label className="block text-[11px] text-slate-600 mb-1">编号前缀</label>
                  <input
                    type="text"
                    value={autoPrefix}
                    onChange={(e) => {
                      const next = e.target.value;
                      setAutoPrefix(next);
                      onSelectSchema(col, {
                        type: 'auto_number',
                        title: normalizedTitle,
                        autoPrefix: next,
                        autoDigits,
                      });
                    }}
                    placeholder="如 M- 或 NO-"
                    className="w-full h-7 px-2 text-xs font-mono-tabular bg-white border border-slate-200 rounded focus:border-blue-600 outline-none"
                  />
                </div>

                <div>
                  <label className="block text-[11px] text-slate-600 mb-1">数字位数</label>
                  <select
                    value={autoDigits}
                    onChange={(e) => {
                      const d = Number(e.target.value);
                      setAutoDigits(d);
                      onSelectSchema(col, {
                        type: 'auto_number',
                        title: normalizedTitle,
                        autoPrefix,
                        autoDigits: d,
                      });
                    }}
                    className="w-full h-7 px-2 text-xs bg-white border border-slate-200 rounded outline-none"
                  >
                    <option value={1}>1 位 (1, 2, 3)</option>
                    <option value={2}>2 位 (01, 02, 03)</option>
                    <option value={3}>3 位 (001, 002, 003)</option>
                    <option value={4}>4 位 (0001, 0002)</option>
                  </select>
                </div>

                <button
                  type="button"
                  onClick={() => {
                    onGenerateAutoNumbers(col, autoPrefix, autoDigits);
                    onClose();
                  }}
                  className="w-full h-7 text-xs font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded transition-colors cursor-pointer"
                >
                  为已有数据行生成编号
                </button>
              </div>
            </div>
          )}

          <div className="pt-2.5 mt-2.5 border-t border-slate-200 flex justify-end">
            <button
              type="button"
              onClick={() => {
                commitTitleIfChanged();
                onClose();
              }}
              className="h-7 px-3 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 rounded cursor-pointer"
            >
              完成
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
