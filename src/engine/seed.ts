import type { CellData, SheetData, WorkbookData } from '../types/spreadsheet.ts';

export const DEFAULT_ROW_COUNT = 80;
export const DEFAULT_COL_COUNT = 26;
export const DEFAULT_COL_WIDTH = 112;
export const DEFAULT_ROW_HEIGHT = 30;

export function createEmptySheet(id: string, name: string): SheetData {
  return {
    id,
    name,
    rowCount: DEFAULT_ROW_COUNT,
    colCount: DEFAULT_COL_COUNT,
    colWidths: {},
    rowHeights: {},
    colTypes: {},
    frozenRows: 0,
    frozenCols: 0,
    cells: {},
  };
}

function cell(
  raw: string,
  style?: CellData['style']
): CellData {
  return style ? { raw, style } : { raw };
}

export function createDefaultWorkbook(id = 'q4-budget'): WorkbookData {
  const labelStyle: CellData['style'] = {
    bold: true,
    color: '#0f172a',
    align: 'left',
    borderAll: true,
  };

  const textStyle: CellData['style'] = {
    color: '#334155',
    align: 'left',
    borderAll: true,
  };

  const currencyStyle: CellData['style'] = {
    color: '#0f172a',
    align: 'right',
    numberFormat: 'currency_cny',
    borderAll: true,
  };

  const percentStyle: CellData['style'] = {
    color: '#0f172a',
    align: 'right',
    numberFormat: 'percent',
    borderAll: true,
  };

  const totalStyle: CellData['style'] = {
    bold: true,
    bgColor: '#ecfdf5',
    color: '#065f46',
    align: 'right',
    numberFormat: 'currency_cny',
    borderAll: true,
  };

  const totalLabelStyle: CellData['style'] = {
    bold: true,
    bgColor: '#ecfdf5',
    color: '#065f46',
    align: 'left',
    borderAll: true,
  };

  const budgetCells: Record<string, CellData> = {
    '0,0': cell('云原生基础设施扩容', labelStyle),
    '0,1': cell('林致远', textStyle),
    '0,2': cell('280000', currencyStyle),
    '0,3': cell('215600', currencyStyle),
    '0,4': cell('=C1-D1', currencyStyle),
    '0,5': cell('=D1/C1', percentStyle),
    '0,6': cell('=IF(F1>0.9,"需关注","正常")', { ...textStyle, align: 'center' }),

    '1,0': cell('实时协同引擎研发', labelStyle),
    '1,1': cell('陈思琪', textStyle),
    '1,2': cell('195000', currencyStyle),
    '1,3': cell('142000', currencyStyle),
    '1,4': cell('=C2-D2', currencyStyle),
    '1,5': cell('=D2/C2', percentStyle),
    '1,6': cell('=IF(F2>0.9,"需关注","正常")', { ...textStyle, align: 'center' }),

    '2,0': cell('企业安全合规审计', labelStyle),
    '2,1': cell('周明轩', textStyle),
    '2,2': cell('120000', currencyStyle),
    '2,3': cell('111500', currencyStyle),
    '2,4': cell('=C3-D3', currencyStyle),
    '2,5': cell('=D3/C3', percentStyle),
    '2,6': cell('=IF(F3>0.9,"需关注","正常")', { ...textStyle, align: 'center', color: '#b45309', bgColor: '#fef3c7' }),

    '3,0': cell('客户端性能优化专项', labelStyle),
    '3,1': cell('张若琳', textStyle),
    '3,2': cell('150000', currencyStyle),
    '3,3': cell('98400', currencyStyle),
    '3,4': cell('=C4-D4', currencyStyle),
    '3,5': cell('=D4/C4', percentStyle),
    '3,6': cell('=IF(F4>0.9,"需关注","正常")', { ...textStyle, align: 'center' }),

    '4,0': cell('数据可视化组件库', labelStyle),
    '4,1': cell('王皓然', textStyle),
    '4,2': cell('85000', currencyStyle),
    '4,3': cell('61200', currencyStyle),
    '4,4': cell('=C5-D5', currencyStyle),
    '4,5': cell('=D5/C5', percentStyle),
    '4,6': cell('=IF(F5>0.9,"需关注","正常")', { ...textStyle, align: 'center' }),

    '5,0': cell('自动化测试与灰度平台', labelStyle),
    '5,1': cell('苏晓彤', textStyle),
    '5,2': cell('110000', currencyStyle),
    '5,3': cell('79800', currencyStyle),
    '5,4': cell('=C6-D6', currencyStyle),
    '5,5': cell('=D6/C6', percentStyle),
    '5,6': cell('=IF(F6>0.9,"需关注","正常")', { ...textStyle, align: 'center' }),

    '6,0': cell('合计', totalLabelStyle),
    '6,1': cell('=COUNTA(B1:B6)&" 人负责"', { ...totalLabelStyle, align: 'center' }),
    '6,2': cell('=SUM(C1:C6)', totalStyle),
    '6,3': cell('=SUM(D1:D6)', totalStyle),
    '6,4': cell('=SUM(E1:E6)', totalStyle),
    '6,5': cell('=D7/C7', { ...totalStyle, numberFormat: 'percent' }),
    '6,6': cell('=COUNTIF(G1:G6,"正常")&" 项正常"', { ...totalLabelStyle, align: 'center' }),

    '8,0': cell('关键指标汇总', { bold: true, color: '#0f172a', fontSize: 13 }),
    '9,0': cell('单模块平均预算', textStyle),
    '9,1': cell('=AVERAGE(C1:C6)', currencyStyle),
    '10,0': cell('最高单模块预算', textStyle),
    '10,1': cell('=MAX(C1:C6)', currencyStyle),
    '11,0': cell('最低单模块预算', textStyle),
    '11,1': cell('=MIN(C1:C6)', currencyStyle),
  };

  const scheduleCells: Record<string, CellData> = {
    '0,0': cell('M-01', { ...textStyle, align: 'center' }),
    '0,1': cell('WebSocket 房间广播协议定型', labelStyle),
    '0,2': cell('陈思琪', textStyle),
    '0,3': cell('10', { ...textStyle, align: 'right', numberFormat: 'number' }),
    '0,4': cell('10', { ...textStyle, align: 'right', numberFormat: 'number' }),
    '0,5': cell('=E1/D1', percentStyle),

    '1,0': cell('M-02', { ...textStyle, align: 'center' }),
    '1,1': cell('公式解析器与循环引用检测', labelStyle),
    '1,2': cell('张若琳', textStyle),
    '1,3': cell('14', { ...textStyle, align: 'right', numberFormat: 'number' }),
    '1,4': cell('12', { ...textStyle, align: 'right', numberFormat: 'number' }),
    '1,5': cell('=E2/D2', percentStyle),

    '2,0': cell('M-03', { ...textStyle, align: 'center' }),
    '2,1': cell('XLSX 双向导入导出适配', labelStyle),
    '2,2': cell('王皓然', textStyle),
    '2,3': cell('8', { ...textStyle, align: 'right', numberFormat: 'number' }),
    '2,4': cell('6', { ...textStyle, align: 'right', numberFormat: 'number' }),
    '2,5': cell('=E3/D3', percentStyle),

    '3,0': cell('汇总', totalLabelStyle),
    '3,1': cell('整体排期进度', totalLabelStyle),
    '3,2': cell('研发团队', { ...totalLabelStyle, align: 'center' }),
    '3,3': cell('=SUM(D1:D3)', { ...totalStyle, numberFormat: 'number' }),
    '3,4': cell('=SUM(E1:E3)', { ...totalStyle, numberFormat: 'number' }),
    '3,5': cell('=E4/D4', { ...totalStyle, numberFormat: 'percent' }),
  };

  return {
    id,
    title: '2026 Q4 研发预算与排期表',
    revision: 1,
    updatedAt: Date.now(),
    sheets: [
      {
        id: 'sheet-budget',
        name: 'Q4 预算明细',
        rowCount: DEFAULT_ROW_COUNT,
        colCount: DEFAULT_COL_COUNT,
        colWidths: { 0: 196, 1: 110, 2: 136, 3: 136, 4: 136, 5: 100, 6: 120 },
        rowHeights: { 6: 34 },
        colTypes: {
          0: { type: 'text', title: '部门 / 项目模块' },
          1: { type: 'person', title: '负责人', options: ['林致远', '陈思琪', '周明轩', '张若琳', '王皓然', '苏晓彤'] },
          2: { type: 'currency_cny', title: 'Q4 预算 (元)' },
          3: { type: 'currency_cny', title: '已支出 (元)' },
          4: { type: 'currency_cny', title: '剩余额度 (元)' },
          5: { type: 'progress', title: '执行率' },
          6: { type: 'select', title: '状态评估', options: ['正常', '需关注', '超支'] },
        },
        frozenRows: 0,
        frozenCols: 0,
        cells: budgetCells,
      },
      {
        id: 'sheet-schedule',
        name: '里程碑排期',
        rowCount: DEFAULT_ROW_COUNT,
        colCount: DEFAULT_COL_COUNT,
        colWidths: { 0: 120, 1: 240, 2: 110, 3: 110, 4: 110, 5: 120 },
        rowHeights: {},
        colTypes: {
          0: { type: 'auto_number', title: '里程碑编号', autoPrefix: 'M-', autoDigits: 2 },
          1: { type: 'text', title: '任务名称' },
          2: { type: 'person', title: '负责人', options: ['林致远', '陈思琪', '周明轩', '张若琳', '王皓然', '苏晓彤'] },
          3: { type: 'number', title: '计划人天' },
          4: { type: 'number', title: '完成人天' },
          5: { type: 'progress', title: '进度' },
        },
        frozenRows: 0,
        frozenCols: 0,
        cells: scheduleCells,
      },
    ],
  };
}

export function createBlankWorkbook(id: string, title: string): WorkbookData {
  return {
    id,
    title,
    revision: 1,
    updatedAt: Date.now(),
    sheets: [createEmptySheet('sheet-1', '工作表1')],
  };
}
