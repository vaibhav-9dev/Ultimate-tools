import React, { useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  BarChart3,
  Bold,
  Calculator,
  Download,
  FileSpreadsheet,
  Filter,
  Italic,
  Lock,
  MessageSquare,
  Plus,
  Search,
  SortAsc,
  SortDesc,
  Table2,
  Trash2,
  Underline,
  Unlock,
  Upload,
} from 'lucide-react';
import type {
  CellData,
  CellFormatType,
  ChartType,
  OfficeDocument,
  SheetChart,
  SheetData,
  SpreadsheetData,
} from '../../types/office';
import {
  colIndexToLetter,
  evaluateWorkbook,
  formatCellDisplay,
  formatCellRef,
  parseCellRef,
  SUPPORTED_FUNCTIONS,
} from '../../engines/formulaEngine';
import {
  exportSpreadsheetFile,
  exportSpreadsheetPdf,
  importSpreadsheetFile,
} from '../../engines/officeInterop';
import { SvgChart } from '../charts/SvgChart';

interface SpreadsheetEditorProps {
  doc: OfficeDocument;
  onChange: (updated: OfficeDocument) => void;
}

type ExcelTab = 'File' | 'Home' | 'Insert' | 'Formulas' | 'Data' | 'Review' | 'View';

const CHART_TYPES: { id: ChartType; label: string }[] = [
  { id: 'column', label: 'Column' },
  { id: 'bar', label: 'Bar' },
  { id: 'line', label: 'Line' },
  { id: 'area', label: 'Area' },
  { id: 'pie', label: 'Pie' },
  { id: 'doughnut', label: 'Doughnut' },
  { id: 'scatter', label: 'Scatter' },
  { id: 'bubble', label: 'Bubble' },
  { id: 'radar', label: 'Radar' },
  { id: 'waterfall', label: 'Waterfall' },
  { id: 'histogram', label: 'Histogram' },
  { id: 'combo', label: 'Combo' },
];

export const SpreadsheetEditor: React.FC<SpreadsheetEditorProps> = ({ doc, onChange }) => {
  const data: SpreadsheetData = doc.excelData || {
    sheets: [
      {
        id: 'sheet-1',
        name: 'Sheet1',
        cells: {},
        colWidths: {},
        rowHeights: {},
        hiddenRows: [],
        hiddenCols: [],
        freezeRow: 0,
        freezeCol: 0,
        merges: [],
        conditionalRules: [],
        charts: [],
        protected: false,
        rowCount: 80,
        colCount: 26,
      },
    ],
    activeSheetId: 'sheet-1',
    namedRanges: {},
    workbookProtected: false,
    scenarios: [],
  };

  const activeSheet = data.sheets.find((s) => s.id === data.activeSheetId) || data.sheets[0];

  const [tab, setTab] = useState<ExcelTab>('Home');
  const [selStart, setSelStart] = useState<{ row: number; col: number }>({ row: 0, col: 0 });
  const [selEnd, setSelEnd] = useState<{ row: number; col: number }>({ row: 0, col: 0 });
  const [editingCell, setEditingCell] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState('');
  const [showFormulas, setShowFormulas] = useState(false);
  const [traceAudit, setTraceAudit] = useState(false);
  const [filterText, setFilterText] = useState('');
  const [panel, setPanel] = useState<'none' | 'functions' | 'pivot' | 'goalseek' | 'scenarios' | 'condformat' | 'validation'>('none');
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  // Pivot / Goal Seek / Validation states
  const [goalTargetCell, setGoalTargetCell] = useState('D6');
  const [goalTargetVal, setGoalTargetVal] = useState('10000');
  const [goalChangeCell, setGoalChangeCell] = useState('B2');
  const [pivotRowCol, setPivotRowCol] = useState(0);
  const [pivotValCol, setPivotValCol] = useState(1);
  const [pivotAgg, setPivotAgg] = useState<'SUM' | 'COUNT' | 'AVG'>('SUM');
  const [condOp, setCondOp] = useState<'gt' | 'lt' | 'eq' | 'contains'>('gt');
  const [condVal, setCondVal] = useState('0');
  const [condBg, setCondBg] = useState('#dcfce7');
  const [valListInput, setValListInput] = useState('Approved, Pending, Rejected');
  const [scenarioName, setScenarioName] = useState('');
  const [findQuery, setFindQuery] = useState('');

  const fileInputRef = useRef<HTMLInputElement>(null);
  const gridContainerRef = useRef<HTMLDivElement>(null);

  const evaluated = useMemo(() => evaluateWorkbook(data.sheets, data.namedRanges), [data.sheets, data.namedRanges]);

  const activeRef = formatCellRef(selStart.row, selStart.col);
  const activeCell = activeSheet.cells[activeRef];
  const formulaBarValue = editingCell === activeRef ? editDraft : activeCell?.raw || '';

  const selBounds = useMemo(() => {
    const r1 = Math.min(selStart.row, selEnd.row);
    const r2 = Math.max(selStart.row, selEnd.row);
    const c1 = Math.min(selStart.col, selEnd.col);
    const c2 = Math.max(selStart.col, selEnd.col);
    return { r1, r2, c1, c2, rangeRef: r1 === r2 && c1 === c2 ? formatCellRef(r1, c1) : `${formatCellRef(r1, c1)}:${formatCellRef(r2, c2)}` };
  }, [selStart, selEnd]);

  const selectionStats = useMemo(() => {
    const nums: number[] = [];
    let count = 0;
    for (let r = selBounds.r1; r <= selBounds.r2; r++) {
      for (let c = selBounds.c1; c <= selBounds.c2; c++) {
        const ref = formatCellRef(r, c);
        const v = evaluated.values[activeSheet.id]?.[ref] ?? evaluated.spills[activeSheet.id]?.[ref];
        if (v !== null && v !== undefined && v !== '') {
          count++;
          if (typeof v === 'number') nums.push(v);
        }
      }
    }
    const sum = nums.reduce((a, b) => a + b, 0);
    return {
      count,
      numCount: nums.length,
      sum,
      avg: nums.length ? sum / nums.length : 0,
    };
  }, [selBounds, evaluated, activeSheet.id]);

  const updateSheet = (updater: (s: SheetData) => SheetData) => {
    if (activeSheet.protected || data.workbookProtected) {
      setStatusMsg('Sheet or workbook is protected. Unlock to edit.');
      return;
    }
    onChange({
      ...doc,
      updatedAt: Date.now(),
      excelData: {
        ...data,
        sheets: data.sheets.map((s) => (s.id === activeSheet.id ? updater(s) : s)),
      },
    });
  };

  const commitCellValue = (ref: string, raw: string) => {
    updateSheet((s) => {
      const nextCells = { ...s.cells };
      const existing = nextCells[ref] || { raw: '' };
      if (!raw && !existing.style && !existing.comment && !existing.validationList) {
        delete nextCells[ref];
      } else {
        nextCells[ref] = { ...existing, raw };
      }
      return { ...s, cells: nextCells };
    });
  };

  const applyStyleToSelection = (patch: Partial<NonNullable<CellData['style']>>) => {
    updateSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = selBounds.r1; r <= selBounds.r2; r++) {
        for (let c = selBounds.c1; c <= selBounds.c2; c++) {
          const ref = formatCellRef(r, c);
          const cur = nextCells[ref] || { raw: '' };
          nextCells[ref] = {
            ...cur,
            style: { ...cur.style, ...patch },
          };
        }
      }
      return { ...s, cells: nextCells };
    });
  };

  const handleSortColumn = (dir: 'asc' | 'desc') => {
    const col = selStart.col;
    updateSheet((s) => {
      const populatedRows: number[] = [];
      for (let r = 1; r < s.rowCount; r++) {
        let hasAny = false;
        for (let c = 0; c < s.colCount; c++) {
          if (s.cells[formatCellRef(r, c)]?.raw) {
            hasAny = true;
            break;
          }
        }
        if (hasAny) populatedRows.push(r);
      }
      const rowObjects = populatedRows.map((r) => {
        const rowData: Record<number, CellData> = {};
        for (let c = 0; c < s.colCount; c++) {
          const cell = s.cells[formatCellRef(r, c)];
          if (cell) rowData[c] = cell;
        }
        const sortVal = evaluated.values[s.id]?.[formatCellRef(r, col)] ?? s.cells[formatCellRef(r, col)]?.raw ?? '';
        return { rowData, sortVal };
      });
      rowObjects.sort((a, b) => {
        if (typeof a.sortVal === 'number' && typeof b.sortVal === 'number') {
          return dir === 'asc' ? a.sortVal - b.sortVal : b.sortVal - a.sortVal;
        }
        return dir === 'asc'
          ? String(a.sortVal).localeCompare(String(b.sortVal))
          : String(b.sortVal).localeCompare(String(a.sortVal));
      });
      const nextCells = { ...s.cells };
      populatedRows.forEach((r) => {
        for (let c = 0; c < s.colCount; c++) delete nextCells[formatCellRef(r, c)];
      });
      rowObjects.forEach((obj, idx) => {
        const targetRow = 1 + idx;
        for (const [cStr, cell] of Object.entries(obj.rowData)) {
          nextCells[formatCellRef(targetRow, Number(cStr))] = cell;
        }
      });
      return { ...s, cells: nextCells };
    });
    setStatusMsg(`Sorted by column ${colIndexToLetter(col)} (${dir === 'asc' ? 'A→Z' : 'Z→A'})`);
  };

  const handleRemoveDuplicates = () => {
    const col = selStart.col;
    updateSheet((s) => {
      const seen = new Set<string>();
      const nextCells = { ...s.cells };
      let removed = 0;
      for (let r = 1; r < s.rowCount; r++) {
        const ref = formatCellRef(r, col);
        const val = String(evaluated.values[s.id]?.[ref] ?? s.cells[ref]?.raw ?? '').trim();
        if (!val) continue;
        if (seen.has(val.toLowerCase())) {
          for (let c = 0; c < s.colCount; c++) delete nextCells[formatCellRef(r, c)];
          removed++;
        } else {
          seen.add(val.toLowerCase());
        }
      }
      setStatusMsg(`Removed ${removed} duplicate rows in column ${colIndexToLetter(col)}.`);
      return { ...s, cells: nextCells };
    });
  };

  const handleFlashFill = () => {
    const col = selStart.col;
    if (col === 0) {
      setStatusMsg('Select a target column to the right of source data for Flash Fill.');
      return;
    }
    const seed = activeSheet.cells[formatCellRef(1, col)]?.raw;
    const src1 = String(evaluated.values[activeSheet.id]?.[formatCellRef(1, col - 1)] ?? '');
    if (!seed || !src1) {
      setStatusMsg('Provide an example output in row 2 of the selected column first.');
      return;
    }
    const isUpper = seed === src1.toUpperCase();
    const isLower = seed === src1.toLowerCase();
    const firstWord = src1.split(/\s+/)[0] === seed;

    updateSheet((s) => {
      const nextCells = { ...s.cells };
      for (let r = 2; r < s.rowCount; r++) {
        const srcVal = String(evaluated.values[s.id]?.[formatCellRef(r, col - 1)] ?? '');
        if (!srcVal) continue;
        let out = srcVal;
        if (isUpper) out = srcVal.toUpperCase();
        else if (isLower) out = srcVal.toLowerCase();
        else if (firstWord) out = srcVal.split(/\s+/)[0];
        nextCells[formatCellRef(r, col)] = { raw: out };
      }
      return { ...s, cells: nextCells };
    });
    setStatusMsg('Flash Fill applied down the column.');
  };

  const handleBuildPivot = () => {
    const groups = new Map<string, number[]>();
    for (let r = 1; r < activeSheet.rowCount; r++) {
      const k = String(evaluated.values[activeSheet.id]?.[formatCellRef(r, pivotRowCol)] ?? '').trim();
      const v = evaluated.values[activeSheet.id]?.[formatCellRef(r, pivotValCol)];
      if (!k) continue;
      const num = typeof v === 'number' ? v : Number(v);
      if (!groups.has(k)) groups.set(k, []);
      if (!Number.isNaN(num)) groups.get(k)!.push(num);
    }

    const pivotCells: Record<string, CellData> = {
      A1: { raw: String(activeSheet.cells[formatCellRef(0, pivotRowCol)]?.raw || 'Group'), style: { bold: true, bgColor: '#e2e8f0' } },
      B1: { raw: `${pivotAgg} of ${activeSheet.cells[formatCellRef(0, pivotValCol)]?.raw || 'Value'}`, style: { bold: true, bgColor: '#e2e8f0', align: 'right' } },
    };
    let rowIdx = 1;
    groups.forEach((nums, key) => {
      const agg =
        pivotAgg === 'COUNT'
          ? nums.length
          : pivotAgg === 'AVG'
          ? nums.length
            ? nums.reduce((a, b) => a + b, 0) / nums.length
            : 0
          : nums.reduce((a, b) => a + b, 0);
      pivotCells[formatCellRef(rowIdx, 0)] = { raw: key };
      pivotCells[formatCellRef(rowIdx, 1)] = { raw: String(Math.round(agg * 100) / 100), style: { numberFormat: 'number' } };
      rowIdx++;
    });

    const newSheet: SheetData = {
      id: `sheet-${Date.now()}`,
      name: `Pivot_${data.sheets.length + 1}`,
      cells: pivotCells,
      colWidths: { 0: 160, 1: 140 },
      rowHeights: {},
      hiddenRows: [],
      hiddenCols: [],
      freezeRow: 1,
      freezeCol: 0,
      merges: [],
      conditionalRules: [],
      charts: [
        {
          id: `pchart-${Date.now()}`,
          title: `Pivot Summary (${pivotAgg})`,
          type: 'column',
          dataRange: `A1:B${rowIdx}`,
          showLegend: true,
          showGrid: true,
        },
      ],
      protected: false,
      rowCount: 40,
      colCount: 12,
    };

    onChange({
      ...doc,
      updatedAt: Date.now(),
      excelData: {
        ...data,
        sheets: [...data.sheets, newSheet],
        activeSheetId: newSheet.id,
      },
    });
    setPanel('none');
    setStatusMsg(`Created pivot sheet "${newSheet.name}" with ${groups.size} groups.`);
  };

  const handleRunGoalSeek = () => {
    const targetVal = Number(goalTargetVal);
    if (Number.isNaN(targetVal)) return;
    const tRef = goalTargetCell.toUpperCase();
    const cRef = goalChangeCell.toUpperCase();
    let x = Number(activeSheet.cells[cRef]?.raw || 0) || 1;

    // Secant / finite-difference solver
    for (let iter = 0; iter < 30; iter++) {
      const evalAt = (val: number) => {
        const cloneSheets = data.sheets.map((s) =>
          s.id === activeSheet.id
            ? { ...s, cells: { ...s.cells, [cRef]: { ...s.cells[cRef], raw: String(val) } } }
            : s
        );
        const res = evaluateWorkbook(cloneSheets, data.namedRanges);
        return Number(res.values[activeSheet.id]?.[tRef] ?? 0);
      };
      const fx = evalAt(x) - targetVal;
      if (Math.abs(fx) < 1e-4) break;
      const dx = Math.max(1e-4, Math.abs(x) * 1e-4);
      const deriv = (evalAt(x + dx) - evalAt(x)) / dx;
      if (Math.abs(deriv) < 1e-9) break;
      x = x - fx / deriv;
    }

    commitCellValue(cRef, String(Math.round(x * 10000) / 10000));
    setStatusMsg(`Goal Seek converged: ${cRef} = ${Math.round(x * 100) / 100}`);
    setPanel('none');
  };

  const insertChart = (type: ChartType) => {
    const range = selBounds.r2 > selBounds.r1 ? selBounds.rangeRef : 'A1:C5';
    const chart: SheetChart = {
      id: `chart-${Date.now()}`,
      title: `${activeSheet.name} (${type.toUpperCase()})`,
      type,
      dataRange: range,
      showLegend: true,
      showGrid: true,
    };
    updateSheet((s) => ({ ...s, charts: [...s.charts, chart] }));
    setStatusMsg(`Inserted ${type} chart for ${range}`);
  };

  const resolveChartSeries = (chart: SheetChart) => {
    const [p1Str, p2Str] = chart.dataRange.split(':');
    const p1 = parseCellRef(p1Str || 'A1') || { row: 0, col: 0 };
    const p2 = parseCellRef(p2Str || 'C5') || { row: 4, col: 2 };
    const r1 = Math.min(p1.row, p2.row);
    const r2 = Math.max(p1.row, p2.row);
    const c1 = Math.min(p1.col, p2.col);
    const c2 = Math.max(p1.col, p2.col);

    const labels: string[] = [];
    for (let r = r1 + 1; r <= r2; r++) {
      const ref = formatCellRef(r, c1);
      labels.push(String(evaluated.values[activeSheet.id]?.[ref] ?? `Row ${r + 1}`));
    }
    const palette = ['#0f6cbd', '#0d9488', '#d97706', '#6366f1'];
    const series = [];
    for (let c = c1 + 1; c <= c2; c++) {
      const name = String(evaluated.values[activeSheet.id]?.[formatCellRef(r1, c)] ?? `Series ${c}`);
      const values: number[] = [];
      for (let r = r1 + 1; r <= r2; r++) {
        const v = evaluated.values[activeSheet.id]?.[formatCellRef(r, c)];
        values.push(typeof v === 'number' ? v : Number(v) || 0);
      }
      series.push({ name, values, color: palette[(c - c1 - 1) % palette.length] });
    }
    return { labels, series };
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const res = await importSpreadsheetFile(file);
      onChange({ ...doc, title: res.title || doc.title, updatedAt: Date.now(), excelData: res.data });
      setStatusMsg(`Imported ${file.name} (${res.data.sheets.length} sheet${res.data.sheets.length > 1 ? 's' : ''})`);
    } catch (err) {
      setStatusMsg(`Import failed: ${err instanceof Error ? err.message : String(err)}`);
    }
    e.target.value = '';
  };

  const evaluateConditionalStyle = (ref: string, rawVal: unknown) => {
    const pos = parseCellRef(ref);
    if (!pos) return null;
    for (const rule of activeSheet.conditionalRules) {
      const [a, b] = rule.range.split(':');
      const p1 = parseCellRef(a);
      const p2 = parseCellRef(b || a);
      if (!p1 || !p2) continue;
      if (pos.row >= p1.row && pos.row <= p2.row && pos.col >= p1.col && pos.col <= p2.col) {
        const num = typeof rawVal === 'number' ? rawVal : Number(rawVal);
        const t1 = Number(rule.value1);
        let hit = false;
        if (rule.operator === 'gt' && !Number.isNaN(num)) hit = num > t1;
        else if (rule.operator === 'lt' && !Number.isNaN(num)) hit = num < t1;
        else if (rule.operator === 'eq') hit = String(rawVal ?? '') === rule.value1;
        else if (rule.operator === 'contains') hit = String(rawVal ?? '').toLowerCase().includes(rule.value1.toLowerCase());
        if (hit) return { backgroundColor: rule.bgColor, color: rule.textColor };
      }
    }
    return null;
  };

  const visibleCols = useMemo(
    () => Array.from({ length: Math.min(26, activeSheet.colCount) }, (_, i) => i).filter((c) => !activeSheet.hiddenCols.includes(c)),
    [activeSheet.colCount, activeSheet.hiddenCols]
  );

  const visibleRows = useMemo(() => {
    const rows = Array.from({ length: Math.min(100, activeSheet.rowCount) }, (_, i) => i).filter((r) => !activeSheet.hiddenRows.includes(r));
    if (!filterText.trim()) return rows;
    const q = filterText.toLowerCase();
    return rows.filter((r) => {
      if (r === 0) return true;
      for (let c = 0; c < 15; c++) {
        const v = String(evaluated.values[activeSheet.id]?.[formatCellRef(r, c)] ?? '').toLowerCase();
        if (v.includes(q)) return true;
      }
      return false;
    });
  }, [activeSheet.rowCount, activeSheet.hiddenRows, activeSheet.id, filterText, evaluated]);

  const activePrecedents = traceAudit ? evaluated.precedents[`${activeSheet.id}!${activeRef}`] || [] : [];
  const activeDependents = traceAudit ? evaluated.dependents[`${activeSheet.id}!${activeRef}`] || [] : [];

  return (
    <div className="flex flex-col h-full bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.ods,.csv,.tsv,.json" className="hidden" onChange={handleImport} />

      {/* Ribbon */}
      <div className="border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
        <div className="flex items-center justify-between px-3 pt-1.5 border-b border-slate-100 dark:border-slate-800">
          <div className="flex items-center gap-1 overflow-x-auto">
            {(['File', 'Home', 'Insert', 'Formulas', 'Data', 'Review', 'View'] as ExcelTab[]).map((t) => (
              <button
                key={t}
                onClick={() => setTab(t)}
                className={`px-3 py-1.5 text-xs font-medium rounded-t-md whitespace-nowrap shrink-0 transition-colors ${
                  tab === t
                    ? 'bg-slate-100 dark:bg-slate-800 text-[var(--office-accent)] border-b-2 border-[var(--office-accent)]'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                }`}
              >
                {t}
              </button>
            ))}
          </div>
          {statusMsg && <span className="text-xs text-sky-600 dark:text-sky-400 pr-2 truncate max-w-sm">{statusMsg}</span>}
        </div>

        <div className="flex flex-wrap items-center gap-1.5 px-3 py-2 min-h-[44px]">
          {tab === 'File' && (
            <>
              <button onClick={() => fileInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                <Upload className="w-3.5 h-3.5" /> Import XLSX / XLS / ODS / CSV / JSON
              </button>
              <button onClick={() => exportSpreadsheetFile(doc.title, data, 'xlsx')} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                <Download className="w-3.5 h-3.5" /> Export XLSX
              </button>
              <button onClick={() => exportSpreadsheetFile(doc.title, data, 'ods')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export ODS</button>
              <button onClick={() => exportSpreadsheetFile(doc.title, data, 'csv')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export CSV</button>
              <button onClick={() => exportSpreadsheetFile(doc.title, data, 'tsv')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export TSV</button>
              <button onClick={() => exportSpreadsheetFile(doc.title, data, 'json')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export JSON</button>
              <button onClick={() => exportSpreadsheetPdf(doc.title, data)} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export PDF</button>
            </>
          )}

          {tab === 'Home' && (
            <>
              <button onClick={() => applyStyleToSelection({ bold: !activeCell?.style?.bold })} className={`p-1.5 rounded ${activeCell?.style?.bold ? 'bg-slate-200 dark:bg-slate-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`} title="Bold"><Bold className="w-4 h-4" /></button>
              <button onClick={() => applyStyleToSelection({ italic: !activeCell?.style?.italic })} className={`p-1.5 rounded ${activeCell?.style?.italic ? 'bg-slate-200 dark:bg-slate-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`} title="Italic"><Italic className="w-4 h-4" /></button>
              <button onClick={() => applyStyleToSelection({ underline: !activeCell?.style?.underline })} className={`p-1.5 rounded ${activeCell?.style?.underline ? 'bg-slate-200 dark:bg-slate-700' : 'hover:bg-slate-100 dark:hover:bg-slate-800'}`} title="Underline"><Underline className="w-4 h-4" /></button>

              <label className="flex items-center gap-1 px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-xs cursor-pointer" title="Fill Color">
                <span>Fill</span>
                <input type="color" defaultValue="#fef08a" onChange={(e) => applyStyleToSelection({ bgColor: e.target.value })} className="w-4 h-4 border-0 bg-transparent cursor-pointer" />
              </label>
              <label className="flex items-center gap-1 px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-xs cursor-pointer" title="Font Color">
                <span>Text</span>
                <input type="color" defaultValue="#0f172a" onChange={(e) => applyStyleToSelection({ color: e.target.value })} className="w-4 h-4 border-0 bg-transparent cursor-pointer" />
              </label>

              <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />
              <button onClick={() => applyStyleToSelection({ align: 'left' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignLeft className="w-4 h-4" /></button>
              <button onClick={() => applyStyleToSelection({ align: 'center' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignCenter className="w-4 h-4" /></button>
              <button onClick={() => applyStyleToSelection({ align: 'right' })} className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignRight className="w-4 h-4" /></button>

              <select
                value={activeCell?.style?.numberFormat || 'general'}
                onChange={(e) => applyStyleToSelection({ numberFormat: e.target.value as CellFormatType })}
                className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                <option value="general">General</option>
                <option value="number">Number (1,234.00)</option>
                <option value="currency">Currency ($1,234.00)</option>
                <option value="percent">Percent (12.0%)</option>
                <option value="date">Date (YYYY-MM-DD)</option>
                <option value="text">Text</option>
              </select>

              <button
                onClick={() => applyStyleToSelection({ borderTop: true, borderRight: true, borderBottom: true, borderLeft: true })}
                className="px-2 py-1 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
              >
                All Borders
              </button>

              <button
                onClick={() =>
                  updateSheet((s) => ({
                    ...s,
                    merges: [...s.merges, { startRow: selBounds.r1, startCol: selBounds.c1, endRow: selBounds.r2, endCol: selBounds.c2 }],
                  }))
                }
                className="px-2 py-1 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
              >
                Merge Cells
              </button>

              <button onClick={() => setPanel(panel === 'condformat' ? 'none' : 'condformat')} className="px-2 py-1 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                Conditional Formatting
              </button>

              <button
                onClick={() => {
                  const targetRef = formatCellRef(selBounds.r2 + 1, selStart.col);
                  const sumRange = `${formatCellRef(selBounds.r1, selStart.col)}:${formatCellRef(selBounds.r2, selStart.col)}`;
                  commitCellValue(targetRef, `=SUM(${sumRange})`);
                }}
                className="ml-auto px-2.5 py-1 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap"
              >
                AutoSum
              </button>
            </>
          )}

          {tab === 'Insert' && (
            <>
              <div className="flex items-center gap-1 flex-wrap">
                <BarChart3 className="w-4 h-4 text-slate-500 mr-1" />
                {CHART_TYPES.map((ct) => (
                  <button
                    key={ct.id}
                    onClick={() => insertChart(ct.id)}
                    className="px-2 py-1 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                  >
                    + {ct.label}
                  </button>
                ))}
              </div>
              <button onClick={() => setPanel('pivot')} className="ml-auto flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                <Table2 className="w-3.5 h-3.5" /> Pivot Table
              </button>
            </>
          )}

          {tab === 'Formulas' && (
            <>
              <button onClick={() => setPanel(panel === 'functions' ? 'none' : 'functions')} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                <Calculator className="w-3.5 h-3.5" /> Function Library ({SUPPORTED_FUNCTIONS.length})
              </button>
              <button
                onClick={() => {
                  const name = prompt('Enter Named Range identifier (e.g. SalesData):');
                  if (!name) return;
                  onChange({
                    ...doc,
                    excelData: {
                      ...data,
                      namedRanges: { ...data.namedRanges, [name.trim()]: `${activeSheet.name}!${selBounds.rangeRef}` },
                    },
                  });
                  setStatusMsg(`Defined Named Range "${name.trim()}" = ${activeSheet.name}!${selBounds.rangeRef}`);
                }}
                className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                Define Name ({selBounds.rangeRef})
              </button>
              <button onClick={() => setTraceAudit((v) => !v)} className={`px-2.5 py-1.5 text-xs rounded whitespace-nowrap ${traceAudit ? 'bg-amber-600 text-white' : 'bg-slate-100 dark:bg-slate-800'}`}>
                {traceAudit ? 'Tracing Active Cell' : 'Trace Precedents / Dependents'}
              </button>
              <button onClick={() => setShowFormulas((v) => !v)} className={`px-2.5 py-1.5 text-xs rounded whitespace-nowrap ${showFormulas ? 'bg-slate-800 text-white' : 'bg-slate-100 dark:bg-slate-800'}`}>
                Show Formulas
              </button>
            </>
          )}

          {tab === 'Data' && (
            <>
              <button onClick={() => handleSortColumn('asc')} className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                <SortAsc className="w-3.5 h-3.5" /> Sort A–Z
              </button>
              <button onClick={() => handleSortColumn('desc')} className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                <SortDesc className="w-3.5 h-3.5" /> Sort Z–A
              </button>
              <div className="flex items-center gap-1 px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
                <Filter className="w-3.5 h-3.5 text-slate-400" />
                <input value={filterText} onChange={(e) => setFilterText(e.target.value)} placeholder="Filter rows..." className="text-xs bg-transparent outline-none w-28" />
              </div>
              <button onClick={handleRemoveDuplicates} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Remove Duplicates</button>
              <button onClick={handleFlashFill} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Flash Fill</button>
              <button onClick={() => setPanel(panel === 'validation' ? 'none' : 'validation')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Data Validation</button>
              <button onClick={() => setPanel(panel === 'goalseek' ? 'none' : 'goalseek')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">What-If: Goal Seek</button>
              <button onClick={() => setPanel(panel === 'scenarios' ? 'none' : 'scenarios')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Scenario Manager</button>
            </>
          )}

          {tab === 'Review' && (
            <>
              <button
                onClick={() => {
                  const text = prompt('Enter cell comment / note:', activeCell?.comment || '');
                  if (text === null) return;
                  updateSheet((s) => ({
                    ...s,
                    cells: {
                      ...s.cells,
                      [activeRef]: { ...(s.cells[activeRef] || { raw: '' }), comment: text || undefined },
                    },
                  }));
                }}
                className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <MessageSquare className="w-3.5 h-3.5" /> Add/Edit Cell Note
              </button>
              <button
                onClick={() =>
                  onChange({
                    ...doc,
                    excelData: {
                      ...data,
                      sheets: data.sheets.map((s) => (s.id === activeSheet.id ? { ...s, protected: !s.protected } : s)),
                    },
                  })
                }
                className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                {activeSheet.protected ? <Lock className="w-3.5 h-3.5 text-amber-600" /> : <Unlock className="w-3.5 h-3.5" />}
                {activeSheet.protected ? 'Unprotect Sheet' : 'Protect Sheet'}
              </button>
              <div className="flex items-center gap-1 ml-auto">
                <Search className="w-3.5 h-3.5 text-slate-400" />
                <input
                  value={findQuery}
                  onChange={(e) => setFindQuery(e.target.value)}
                  placeholder="Highlight matching cells..."
                  className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 w-44"
                />
              </div>
            </>
          )}

          {tab === 'View' && (
            <>
              <button
                onClick={() =>
                  updateSheet((s) => ({
                    ...s,
                    freezeRow: s.freezeRow ? 0 : Math.max(1, selStart.row),
                  }))
                }
                className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                {activeSheet.freezeRow ? `Unfreeze Rows (${activeSheet.freezeRow})` : 'Freeze Top Row / Selection'}
              </button>
              <button
                onClick={() => updateSheet((s) => ({ ...s, hiddenCols: s.hiddenCols.includes(selStart.col) ? s.hiddenCols : [...s.hiddenCols, selStart.col] }))}
                className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                Hide Col {colIndexToLetter(selStart.col)}
              </button>
              {activeSheet.hiddenCols.length > 0 && (
                <button onClick={() => updateSheet((s) => ({ ...s, hiddenCols: [] }))} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                  Unhide All Columns
                </button>
              )}
              <button
                onClick={() => updateSheet((s) => ({ ...s, rowCount: s.rowCount + 100 }))}
                className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                +100 Rows
              </button>
            </>
          )}
        </div>
      </div>

      {/* Formula Bar */}
      <div className="flex items-center gap-2 px-3 py-1.5 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800">
        <div className="w-20 px-2 py-1 text-xs font-mono-tabular font-semibold bg-slate-100 dark:bg-slate-800 rounded text-center border border-slate-200 dark:border-slate-700">
          {selBounds.rangeRef}
        </div>
        <button
          onClick={() => setPanel(panel === 'functions' ? 'none' : 'functions')}
          className="px-2 py-1 text-xs font-serif italic font-bold text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded"
          title="Insert Function"
        >
          fx
        </button>
        <input
          value={formulaBarValue}
          onChange={(e) => {
            setEditingCell(activeRef);
            setEditDraft(e.target.value);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              commitCellValue(activeRef, editDraft);
              setEditingCell(null);
            } else if (e.key === 'Escape') {
              setEditingCell(null);
            }
          }}
          onBlur={() => {
            if (editingCell === activeRef) {
              commitCellValue(activeRef, editDraft);
              setEditingCell(null);
            }
          }}
          placeholder="Enter value or Excel formula (e.g. =SUM(B2:B5), =XLOOKUP(...))"
          className="flex-1 px-2.5 py-1 text-xs font-mono-tabular rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 outline-none focus:border-[var(--office-accent)]"
        />
      </div>

      {/* Main Content Area: Grid + Charts + Optional Tool Drawer */}
      <div className="flex flex-1 min-h-0 overflow-hidden">
        <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
          <div
            ref={gridContainerRef}
            tabIndex={0}
            onKeyDown={(e) => {
              if (editingCell) return;
              const activeEl = document.activeElement;
              if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.tagName === 'SELECT') && activeEl !== gridContainerRef.current) {
                return;
              }
              const maxR = activeSheet.rowCount - 1;
              const maxC = activeSheet.colCount - 1;
              if (e.key === 'ArrowDown' || e.key === 'ArrowUp' || e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
                e.preventDefault();
                const dr = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0;
                const dc = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0;
                const base = e.shiftKey ? selEnd : selStart;
                const nr = Math.max(0, Math.min(maxR, base.row + dr));
                const nc = Math.max(0, Math.min(maxC, base.col + dc));
                if (e.shiftKey) {
                  setSelEnd({ row: nr, col: nc });
                } else {
                  setSelStart({ row: nr, col: nc });
                  setSelEnd({ row: nr, col: nc });
                }
              } else if (e.key === 'Tab') {
                e.preventDefault();
                const nc = Math.max(0, Math.min(maxC, selStart.col + (e.shiftKey ? -1 : 1)));
                setSelStart({ row: selStart.row, col: nc });
                setSelEnd({ row: selStart.row, col: nc });
              } else if (e.key === 'Enter' || e.key === 'F2') {
                e.preventDefault();
                setEditingCell(activeRef);
                setEditDraft(activeCell?.raw || '');
              } else if (e.key === 'Delete' || e.key === 'Backspace') {
                e.preventDefault();
                updateSheet((s) => {
                  const nextCells = { ...s.cells };
                  for (let r = selBounds.r1; r <= selBounds.r2; r++) {
                    for (let c = selBounds.c1; c <= selBounds.c2; c++) {
                      const ref = formatCellRef(r, c);
                      const existing = nextCells[ref];
                      if (!existing) continue;
                      if (!existing.style && !existing.comment && !existing.validationList) {
                        delete nextCells[ref];
                      } else {
                        nextCells[ref] = { ...existing, raw: '' };
                      }
                    }
                  }
                  return { ...s, cells: nextCells };
                });
              } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
                e.preventDefault();
                setEditingCell(activeRef);
                setEditDraft(e.key);
              }
            }}
            className="flex-1 overflow-auto relative outline-none"
          >
            <table className="border-collapse table-fixed select-none text-xs">
              <thead className="sticky top-0 z-20 bg-slate-100 dark:bg-slate-800">
                <tr>
                  <th className="w-11 h-7 border border-slate-200 dark:border-slate-700 bg-slate-100 dark:bg-slate-800 text-slate-400 font-normal" />
                  {visibleCols.map((c) => (
                    <th
                      key={c}
                      style={{ width: activeSheet.colWidths[c] || 110 }}
                      className={`h-7 border border-slate-200 dark:border-slate-700 font-medium text-center relative group ${
                        c >= selBounds.c1 && c <= selBounds.c2 ? 'bg-sky-50 dark:bg-sky-950/60 text-[var(--office-accent)]' : 'text-slate-600 dark:text-slate-300'
                      }`}
                    >
                      {colIndexToLetter(c)}
                      <div
                        onMouseDown={(ev) => {
                          ev.preventDefault();
                          const startX = ev.clientX;
                          const startW = activeSheet.colWidths[c] || 110;
                          const onMove = (m: MouseEvent) => {
                            const nextW = Math.max(54, startW + (m.clientX - startX));
                            updateSheet((s) => ({ ...s, colWidths: { ...s.colWidths, [c]: nextW } }));
                          };
                          const onUp = () => {
                            window.removeEventListener('mousemove', onMove);
                            window.removeEventListener('mouseup', onUp);
                          };
                          window.addEventListener('mousemove', onMove);
                          window.addEventListener('mouseup', onUp);
                        }}
                        className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-[var(--office-accent)]"
                      />
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {visibleRows.map((r) => {
                  const isFrozenRow = r < activeSheet.freezeRow;
                  return (
                    <tr
                      key={r}
                      className={isFrozenRow ? 'sticky z-10 bg-white dark:bg-slate-900' : ''}
                      style={isFrozenRow ? { top: 28 + r * 26 } : undefined}
                    >
                      <td
                        className={`h-[26px] border border-slate-200 dark:border-slate-800 text-center text-[11px] font-mono-tabular ${
                          r >= selBounds.r1 && r <= selBounds.r2
                            ? 'bg-sky-50 dark:bg-sky-950/60 text-[var(--office-accent)] font-semibold'
                            : 'bg-slate-50 dark:bg-slate-900 text-slate-400'
                        }`}
                      >
                        {r + 1}
                      </td>
                      {visibleCols.map((c) => {
                        const ref = formatCellRef(r, c);
                        const cell = activeSheet.cells[ref];
                        const isEditing = editingCell === ref;
                        const isSelected = r >= selBounds.r1 && r <= selBounds.r2 && c >= selBounds.c1 && c <= selBounds.c2;
                        const isAnchor = r === selStart.row && c === selStart.col;
                        const rawVal = evaluated.values[activeSheet.id]?.[ref] ?? evaluated.spills[activeSheet.id]?.[ref] ?? null;
                        const display = showFormulas && cell?.raw ? cell.raw : formatCellDisplay(rawVal, cell?.style);
                        const condStyle = evaluateConditionalStyle(ref, rawVal);
                        const isFindHit = findQuery.trim() && display.toLowerCase().includes(findQuery.toLowerCase());
                        const isPrecedent = activePrecedents.includes(`${activeSheet.id}!${ref}`);
                        const isDependent = activeDependents.includes(`${activeSheet.id}!${ref}`);

                        return (
                          <td
                            key={c}
                            onMouseDown={(e) => {
                              if (e.shiftKey) {
                                setSelEnd({ row: r, col: c });
                              } else {
                                if (editingCell && editingCell !== ref) {
                                  commitCellValue(editingCell, editDraft);
                                  setEditingCell(null);
                                }
                                setSelStart({ row: r, col: c });
                                setSelEnd({ row: r, col: c });
                              }
                              gridContainerRef.current?.focus({ preventScroll: true });
                            }}
                            onDoubleClick={() => {
                              setEditingCell(ref);
                              setEditDraft(cell?.raw || '');
                            }}
                            title={cell?.comment ? `Note: ${cell.comment}` : undefined}
                            style={{
                              backgroundColor: condStyle?.backgroundColor || cell?.style?.bgColor || undefined,
                              color: condStyle?.color || cell?.style?.color || undefined,
                              fontWeight: cell?.style?.bold ? 700 : undefined,
                              fontStyle: cell?.style?.italic ? 'italic' : undefined,
                              textDecoration: cell?.style?.underline ? 'underline' : undefined,
                              textAlign:
                                cell?.style?.align || (typeof rawVal === 'number' && !showFormulas ? 'right' : 'left'),
                              borderTop: cell?.style?.borderTop ? '1px solid #475569' : undefined,
                              borderRight: cell?.style?.borderRight ? '1px solid #475569' : undefined,
                              borderBottom: cell?.style?.borderBottom ? '1px solid #475569' : undefined,
                              borderLeft: cell?.style?.borderLeft ? '1px solid #475569' : undefined,
                            }}
                            className={`relative h-[26px] px-1.5 border border-slate-200 dark:border-slate-800 truncate tabular-nums cursor-cell ${
                              isAnchor
                                ? 'ring-2 ring-inset ring-[var(--office-accent)] z-10'
                                : isSelected
                                ? 'bg-sky-50/70 dark:bg-sky-950/30'
                                : ''
                            } ${isFindHit ? 'bg-amber-200/70 dark:bg-amber-900/50' : ''} ${
                              isPrecedent ? 'outline outline-2 outline-emerald-500' : isDependent ? 'outline outline-2 outline-indigo-500' : ''
                            }`}
                          >
                            {cell?.comment && (
                              <span className="absolute top-0 right-0 w-0 h-0 border-t-[6px] border-t-amber-500 border-l-[6px] border-l-transparent" />
                            )}

                            {isEditing ? (
                              cell?.validationList?.length ? (
                                <select
                                  autoFocus
                                  value={editDraft}
                                  onChange={(e) => {
                                    commitCellValue(ref, e.target.value);
                                    setEditingCell(null);
                                  }}
                                  onBlur={() => setEditingCell(null)}
                                  className="w-full h-full bg-white dark:bg-slate-900 text-xs outline-none"
                                >
                                  <option value="">-- Select --</option>
                                  {cell.validationList.map((opt) => (
                                    <option key={opt} value={opt}>{opt}</option>
                                  ))}
                                </select>
                              ) : (
                                <input
                                  autoFocus
                                  value={editDraft}
                                  onChange={(e) => setEditDraft(e.target.value)}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      commitCellValue(ref, editDraft);
                                      setEditingCell(null);
                                      setSelStart({ row: Math.min(activeSheet.rowCount - 1, r + 1), col: c });
                                      setSelEnd({ row: Math.min(activeSheet.rowCount - 1, r + 1), col: c });
                                      gridContainerRef.current?.focus({ preventScroll: true });
                                    } else if (e.key === 'Tab') {
                                      e.preventDefault();
                                      commitCellValue(ref, editDraft);
                                      setEditingCell(null);
                                      setSelStart({ row: r, col: Math.min(activeSheet.colCount - 1, c + 1) });
                                      setSelEnd({ row: r, col: Math.min(activeSheet.colCount - 1, c + 1) });
                                      gridContainerRef.current?.focus({ preventScroll: true });
                                    } else if (e.key === 'Escape') {
                                      e.preventDefault();
                                      setEditingCell(null);
                                      gridContainerRef.current?.focus({ preventScroll: true });
                                    }
                                  }}
                                  onBlur={() => {
                                    commitCellValue(ref, editDraft);
                                    setEditingCell(null);
                                  }}
                                  className="w-full h-full bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 outline-none text-xs"
                                />
                              )
                            ) : (
                              <span className={typeof rawVal === 'string' && rawVal.startsWith('#') ? 'text-rose-600 font-semibold' : ''}>
                                {display}
                              </span>
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Embedded Charts Strip */}
          {activeSheet.charts.length > 0 && (
            <div className="border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 flex gap-4 overflow-x-auto max-h-72 shrink-0">
              {activeSheet.charts.map((ch) => {
                const { labels, series } = resolveChartSeries(ch);
                return (
                  <div key={ch.id} className="w-[420px] h-56 shrink-0 border border-slate-200 dark:border-slate-700 rounded-lg p-2 flex flex-col bg-slate-50/50 dark:bg-slate-950/50">
                    <div className="flex items-center justify-between text-[11px] mb-1">
                      <select
                        value={ch.type}
                        onChange={(e) =>
                          updateSheet((s) => ({
                            ...s,
                            charts: s.charts.map((x) => (x.id === ch.id ? { ...x, type: e.target.value as ChartType } : x)),
                          }))
                        }
                        className="px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                      >
                        {CHART_TYPES.map((ct) => (
                          <option key={ct.id} value={ct.id}>{ct.label}</option>
                        ))}
                      </select>
                      <span className="text-slate-500 font-mono-tabular">{ch.dataRange}</span>
                      <button
                        onClick={() => updateSheet((s) => ({ ...s, charts: s.charts.filter((x) => x.id !== ch.id) }))}
                        className="text-slate-400 hover:text-rose-600"
                        title="Remove Chart"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                    <div className="flex-1 min-h-0">
                      <SvgChart type={ch.type} title={ch.title} labels={labels} series={series} width={400} height={190} />
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* Right Side Tool Drawer */}
        {panel !== 'none' && (
          <aside className="w-80 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-4 overflow-y-auto shrink-0 space-y-3 text-xs">
            <div className="flex items-center justify-between">
              <h4 className="font-semibold text-sm">
                {panel === 'functions' && 'Excel Formula Library'}
                {panel === 'pivot' && 'Create Pivot Table'}
                {panel === 'goalseek' && 'What-If: Goal Seek'}
                {panel === 'scenarios' && 'Scenario Manager'}
                {panel === 'condformat' && 'Conditional Formatting'}
                {panel === 'validation' && 'Data Validation Dropdown'}
              </h4>
              <button onClick={() => setPanel('none')} className="text-slate-400 hover:text-slate-700">Close</button>
            </div>

            {panel === 'functions' && (
              <div className="space-y-2">
                {SUPPORTED_FUNCTIONS.map((fn) => (
                  <div
                    key={fn.name}
                    onClick={() => {
                      setEditingCell(activeRef);
                      setEditDraft(`=${fn.name}()`);
                    }}
                    className="p-2 rounded border border-slate-200 dark:border-slate-700 hover:border-[var(--office-accent)] cursor-pointer"
                  >
                    <div className="font-mono-tabular font-semibold text-[var(--office-accent)]">{fn.syntax}</div>
                    <div className="text-slate-500 mt-0.5">{fn.desc}</div>
                  </div>
                ))}
              </div>
            )}

            {panel === 'pivot' && (
              <div className="space-y-3">
                <label className="block">
                  <span className="text-slate-500">Group By Column Index (0=A, 1=B):</span>
                  <input type="number" min={0} max={10} value={pivotRowCol} onChange={(e) => setPivotRowCol(Number(e.target.value))} className="mt-1 w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                </label>
                <label className="block">
                  <span className="text-slate-500">Values Column Index:</span>
                  <input type="number" min={0} max={10} value={pivotValCol} onChange={(e) => setPivotValCol(Number(e.target.value))} className="mt-1 w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                </label>
                <label className="block">
                  <span className="text-slate-500">Aggregation:</span>
                  <select value={pivotAgg} onChange={(e) => setPivotAgg(e.target.value as 'SUM' | 'COUNT' | 'AVG')} className="mt-1 w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800">
                    <option value="SUM">SUM</option>
                    <option value="AVG">AVERAGE</option>
                    <option value="COUNT">COUNT</option>
                  </select>
                </label>
                <button onClick={handleBuildPivot} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Generate Pivot Sheet &amp; Chart
                </button>
              </div>
            )}

            {panel === 'goalseek' && (
              <div className="space-y-3">
                <p className="text-slate-500">Find the input value needed to hit a target formula result.</p>
                <label className="block">
                  <span>Set Formula Cell:</span>
                  <input value={goalTargetCell} onChange={(e) => setGoalTargetCell(e.target.value)} className="mt-1 w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono-tabular" />
                </label>
                <label className="block">
                  <span>To Target Value:</span>
                  <input value={goalTargetVal} onChange={(e) => setGoalTargetVal(e.target.value)} className="mt-1 w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono-tabular" />
                </label>
                <label className="block">
                  <span>By Changing Input Cell:</span>
                  <input value={goalChangeCell} onChange={(e) => setGoalChangeCell(e.target.value)} className="mt-1 w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono-tabular" />
                </label>
                <button onClick={handleRunGoalSeek} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Solve with Goal Seek
                </button>
              </div>
            )}

            {panel === 'scenarios' && (
              <div className="space-y-3">
                <p className="text-slate-500">Save current numeric inputs as a named What-If scenario.</p>
                <div className="flex gap-1.5">
                  <input value={scenarioName} onChange={(e) => setScenarioName(e.target.value)} placeholder="Scenario name..." className="flex-1 px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                  <button
                    onClick={() => {
                      if (!scenarioName.trim()) return;
                      const snapshot: Record<string, string> = {};
                      Object.entries(activeSheet.cells).forEach(([k, v]) => {
                        if (v.raw && !v.raw.startsWith('=')) snapshot[k] = v.raw;
                      });
                      onChange({
                        ...doc,
                        excelData: {
                          ...data,
                          scenarios: [...data.scenarios, { id: `sc-${Date.now()}`, name: scenarioName.trim(), changingCells: snapshot, resultCell: activeRef }],
                        },
                      });
                      setScenarioName('');
                    }}
                    className="px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
                  >
                    Save
                  </button>
                </div>
                {data.scenarios.map((sc) => (
                  <div key={sc.id} className="p-2 rounded border border-slate-200 dark:border-slate-700 flex items-center justify-between">
                    <span className="font-medium">{sc.name}</span>
                    <button
                      onClick={() => {
                        updateSheet((s) => {
                          const nextCells = { ...s.cells };
                          for (const [k, raw] of Object.entries(sc.changingCells)) {
                            nextCells[k] = { ...(nextCells[k] || { raw: '' }), raw };
                          }
                          return { ...s, cells: nextCells };
                        });
                        setStatusMsg(`Loaded scenario "${sc.name}"`);
                      }}
                      className="text-[var(--office-accent)] font-medium"
                    >
                      Apply
                    </button>
                  </div>
                ))}
              </div>
            )}

            {panel === 'condformat' && (
              <div className="space-y-3">
                <p className="text-slate-500">Apply rule to selected range <strong>{selBounds.rangeRef}</strong>:</p>
                <select value={condOp} onChange={(e) => setCondOp(e.target.value as 'gt' | 'lt' | 'eq' | 'contains')} className="w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800">
                  <option value="gt">Greater than (&gt;)</option>
                  <option value="lt">Less than (&lt;)</option>
                  <option value="eq">Equals (=)</option>
                  <option value="contains">Text contains</option>
                </select>
                <input value={condVal} onChange={(e) => setCondVal(e.target.value)} placeholder="Threshold value..." className="w-full px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                <label className="flex items-center justify-between">
                  <span>Highlight Fill:</span>
                  <input type="color" value={condBg} onChange={(e) => setCondBg(e.target.value)} />
                </label>
                <button
                  onClick={() => {
                    updateSheet((s) => ({
                      ...s,
                      conditionalRules: [
                        ...s.conditionalRules,
                        { id: `cf-${Date.now()}`, range: selBounds.rangeRef, operator: condOp, value1: condVal, bgColor: condBg, textColor: '#0f172a' },
                      ],
                    }));
                    setStatusMsg(`Added conditional rule on ${selBounds.rangeRef}`);
                  }}
                  className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium"
                >
                  Apply Rule
                </button>
              </div>
            )}

            {panel === 'validation' && (
              <div className="space-y-3">
                <p className="text-slate-500">Attach dropdown choices to <strong>{selBounds.rangeRef}</strong> (comma-separated):</p>
                <textarea value={valListInput} onChange={(e) => setValListInput(e.target.value)} rows={3} className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                <button
                  onClick={() => {
                    const list = valListInput.split(',').map((s) => s.trim()).filter(Boolean);
                    updateSheet((s) => {
                      const nextCells = { ...s.cells };
                      for (let r = selBounds.r1; r <= selBounds.r2; r++) {
                        for (let c = selBounds.c1; c <= selBounds.c2; c++) {
                          const ref = formatCellRef(r, c);
                          nextCells[ref] = { ...(nextCells[ref] || { raw: '' }), validationList: list };
                        }
                      }
                      return { ...s, cells: nextCells };
                    });
                    setStatusMsg(`Dropdown attached to ${selBounds.rangeRef}. Double-click cell to pick.`);
                  }}
                  className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium"
                >
                  Set Dropdown List
                </button>
              </div>
            )}
          </aside>
        )}
      </div>

      {/* Bottom Sheet Tabs & Status Bar */}
      <footer className="flex items-center justify-between px-3 py-1 bg-white dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 text-xs">
        <div className="flex items-center gap-1 overflow-x-auto">
          <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 mr-1 shrink-0" />
          {data.sheets.map((s) => (
            <button
              key={s.id}
              onClick={() => onChange({ ...doc, excelData: { ...data, activeSheetId: s.id } })}
              onDoubleClick={() => {
                const nextName = prompt('Rename worksheet:', s.name);
                if (nextName?.trim()) {
                  onChange({
                    ...doc,
                    excelData: { ...data, sheets: data.sheets.map((x) => (x.id === s.id ? { ...x, name: nextName.trim() } : x)) },
                  });
                }
              }}
              className={`px-3 py-1 rounded text-xs font-medium whitespace-nowrap ${
                s.id === activeSheet.id
                  ? 'bg-slate-100 dark:bg-slate-800 text-[var(--office-accent)] border-b-2 border-[var(--office-accent)]'
                  : 'text-slate-500 hover:bg-slate-50 dark:hover:bg-slate-800/50'
              }`}
            >
              {s.name}
            </button>
          ))}
          <button
            onClick={() => {
              const id = `sheet-${Date.now()}`;
              const nextSheet: SheetData = {
                id,
                name: `Sheet${data.sheets.length + 1}`,
                cells: {},
                colWidths: {},
                rowHeights: {},
                hiddenRows: [],
                hiddenCols: [],
                freezeRow: 0,
                freezeCol: 0,
                merges: [],
                conditionalRules: [],
                charts: [],
                protected: false,
                rowCount: 80,
                colCount: 26,
              };
              onChange({
                ...doc,
                updatedAt: Date.now(),
                excelData: { ...data, sheets: [...data.sheets, nextSheet], activeSheetId: id },
              });
            }}
            className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
            title="Add Worksheet"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="flex items-center gap-4 text-[11px] text-slate-500 tabular-nums shrink-0">
          <span>Count: {selectionStats.count}</span>
          {selectionStats.numCount > 0 && (
            <>
              <span>Average: {selectionStats.avg.toLocaleString(undefined, { maximumFractionDigits: 2 })}</span>
              <span>Sum: {selectionStats.sum.toLocaleString(undefined, { maximumFractionDigits: 2 })}</span>
            </>
          )}
        </div>
      </footer>
    </div>
  );
};
