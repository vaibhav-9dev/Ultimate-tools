export type AppKind =
  | 'word'
  | 'excel'
  | 'powerpoint'
  | 'pdf'
  | 'notes'
  | 'forms'
  | 'database'
  | 'calendar'
  | 'diagram'
  | 'publisher'
  | 'math'
  | 'ocr'
  | 'files';

export interface DocumentComment {
  id: string;
  author: string;
  text: string;
  createdAt: number;
  resolved: boolean;
  anchorText?: string;
}

export interface DocumentVersion {
  id: string;
  label: string;
  timestamp: number;
  summary: string;
  snapshotJson: string;
}

export interface TrackedChange {
  id: string;
  type: 'insert' | 'delete' | 'format';
  author: string;
  timestamp: number;
  snippet: string;
  accepted?: boolean;
}

export type PageSizeKey = 'A4' | 'Letter' | 'Legal' | 'Custom';

export interface WordDocData {
  html: string;
  pageSize: PageSizeKey;
  customWidthMm?: number;
  customHeightMm?: number;
  orientation: 'portrait' | 'landscape';
  marginsMm: { top: number; right: number; bottom: number; left: number };
  columns: 1 | 2 | 3;
  headerText: string;
  footerText: string;
  showPageNumbers: boolean;
  watermarkText: string;
  pageBgColor: string;
  lineSpacing: number;
  trackChanges: boolean;
  trackedChanges: TrackedChange[];
  footnotes: { id: string; marker: string; text: string }[];
  endnotes: { id: string; marker: string; text: string }[];
  protectedReadOnly: boolean;
  zoom: number;
  mailMergeHeaders: string[];
  mailMergeRows: Record<string, string>[];
}

export type CellFormatType =
  | 'general'
  | 'number'
  | 'currency'
  | 'percent'
  | 'date'
  | 'text';

export interface CellStyle {
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  bgColor?: string;
  align?: 'left' | 'center' | 'right';
  valign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  borderTop?: boolean;
  borderRight?: boolean;
  borderBottom?: boolean;
  borderLeft?: boolean;
  numberFormat?: CellFormatType;
  decimals?: number;
}

export interface CellData {
  raw: string; // User-entered value or formula starting with '='
  style?: CellStyle;
  comment?: string;
  hyperlink?: string;
  validationList?: string[];
}

export interface ConditionalFormatRule {
  id: string;
  range: string; // e.g. "B2:B20"
  operator: 'gt' | 'lt' | 'eq' | 'contains' | 'between';
  value1: string;
  value2?: string;
  bgColor: string;
  textColor: string;
}

export type ChartType =
  | 'column'
  | 'bar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'bubble'
  | 'radar'
  | 'waterfall'
  | 'histogram'
  | 'combo';

export interface SheetChart {
  id: string;
  title: string;
  type: ChartType;
  dataRange: string; // e.g. "A1:C7"
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  showLegend?: boolean;
  showGrid?: boolean;
  accentPalette?: string[];
}

export interface MergeRegion {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface SheetData {
  id: string;
  name: string;
  cells: Record<string, CellData>; // Key: "R:C" (0-indexed) or "A1" -> we use "A1" uppercase keys!
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  hiddenRows: number[];
  hiddenCols: number[];
  freezeRow: number;
  freezeCol: number;
  merges: MergeRegion[];
  conditionalRules: ConditionalFormatRule[];
  charts: SheetChart[];
  protected: boolean;
  rowCount: number;
  colCount: number;
}

export interface WhatIfScenario {
  id: string;
  name: string;
  changingCells: Record<string, string>; // e.g. { "B2": "12000", "B3": "0.08" }
  resultCell: string;
}

export interface SpreadsheetData {
  sheets: SheetData[];
  activeSheetId: string;
  namedRanges: Record<string, string>; // name -> "Sheet1!A1:B10"
  workbookProtected: boolean;
  scenarios: WhatIfScenario[];
}

export type SlideElementType =
  | 'text'
  | 'shape'
  | 'image'
  | 'table'
  | 'chart'
  | 'diagram'
  | 'action';

export type SlideTransitionType =
  | 'none'
  | 'fade'
  | 'slide'
  | 'zoom'
  | 'wipe';

export type ObjectAnimationType =
  | 'none'
  | 'fade-in'
  | 'fly-in'
  | 'zoom-in'
  | 'pulse'
  | 'fade-out';

export interface SlideElement {
  id: string;
  type: SlideElementType;
  x: number; // 0..960
  y: number; // 0..540
  width: number;
  height: number;
  rotation?: number;
  opacity?: number;
  zIndex: number;
  groupId?: string;
  // Text / Shape
  text?: string;
  fontSize?: number;
  fontFamily?: string;
  fontWeight?: 'normal' | 'bold';
  fontStyle?: 'normal' | 'italic';
  textAlign?: 'left' | 'center' | 'right';
  textColor?: string;
  fillColor?: string;
  gradientCss?: string;
  borderColor?: string;
  borderWidth?: number;
  shapeKind?: 'rect' | 'rounded' | 'circle' | 'triangle' | 'arrow' | 'star' | 'diamond';
  // Image
  imageSrc?: string;
  // Table
  tableRows?: string[][];
  // Chart
  chartConfig?: {
    type: ChartType;
    title: string;
    labels: string[];
    series: { name: string; values: number[]; color: string }[];
  };
  // Action / Hyperlink
  hyperlink?: string;
  actionTargetSlide?: number;
  // Animation
  animation?: ObjectAnimationType;
  animationDelayMs?: number;
  animationDurationMs?: number;
}

export interface SlideData {
  id: string;
  layout: 'title' | 'title-content' | 'two-column' | 'comparison' | 'blank';
  background: string;
  backgroundGradient?: string;
  transition: SlideTransitionType;
  transitionDurationMs: number;
  notes: string;
  elements: SlideElement[];
}

export interface PresentationData {
  slides: SlideData[];
  themeName: string;
  masterTitleColor: string;
  masterBodyColor: string;
  masterBg: string;
  showGrid: boolean;
  showGuides: boolean;
  showRuler: boolean;
}

export interface PdfAnnotation {
  id: string;
  pageIndex: number;
  type: 'highlight' | 'note' | 'text' | 'signature' | 'draw';
  x: number; // percentage 0..100
  y: number; // percentage 0..100
  width?: number; // percentage 0..100
  height?: number; // percentage 0..100
  text?: string;
  fontSize?: number;
  color?: string;
  dataUrl?: string; // for signature
  points?: { x: number; y: number }[]; // percentage 0..100 for freehand draw
}

export interface PdfPageNumberOptions {
  enabled: boolean;
  position: 'bottom-center' | 'bottom-right' | 'bottom-left' | 'top-right';
  format: 'number' | 'page-x' | 'x-of-n';
  startNumber: number;
  fontSize: number;
}

export interface PdfWatermarkOptions {
  text: string;
  opacity: number; // 0.05..0.6
  fontSize: number;
  color: string;
  angle: number; // degrees
}

export interface PdfDocData {
  fileName: string;
  base64Pdf?: string; // Optional real PDF bytes stored as base64
  pageCount: number;
  pageLabels: string[];
  rotations: Record<number, number>;
  annotations: PdfAnnotation[];
  watermarkText?: string;
  watermarkOptions?: PdfWatermarkOptions;
  pageNumbers?: PdfPageNumberOptions;
}

export interface NotePage {
  id: string;
  notebook: string;
  title: string;
  tags: string[];
  bodyHtml: string;
  checklist: { id: string; text: string; done: boolean }[];
  updatedAt: number;
}

export interface NotesData {
  pages: NotePage[];
  activePageId: string;
}

export interface FormFieldDef {
  id: string;
  label: string;
  type: 'text' | 'number' | 'date' | 'select' | 'checkbox' | 'textarea';
  required: boolean;
  options?: string[];
  placeholder?: string;
}

export interface FormDocData {
  description: string;
  fields: FormFieldDef[];
  responses: Record<string, string | boolean>[];
}

export interface DbColumnDef {
  id: string;
  name: string;
  type: 'text' | 'number' | 'date' | 'boolean' | 'select';
  options?: string[];
}

export interface DbDocData {
  tableName: string;
  columns: DbColumnDef[];
  rows: Record<string, string | number | boolean>[];
}

export interface DiagramNode {
  id: string;
  label: string;
  kind: 'process' | 'decision' | 'start' | 'data' | 'org';
  x: number;
  y: number;
  width: number;
  height: number;
  color: string;
}

export interface DiagramEdge {
  id: string;
  from: string;
  to: string;
  label?: string;
}

export interface DiagramDocData {
  mode: 'flowchart' | 'mindmap' | 'orgchart';
  nodes: DiagramNode[];
  edges: DiagramEdge[];
}

export interface PublisherDocData {
  preset: 'flyer' | 'brochure' | 'poster' | 'business-card' | 'newsletter';
  elements: SlideElement[];
  background: string;
}

export interface OfficeDocument {
  id: string;
  title: string;
  kind: AppKind;
  folder: string;
  pinned: boolean;
  favorite: boolean;
  deletedAt: number | null;
  createdAt: number;
  updatedAt: number;
  isEncrypted?: boolean;
  passwordSalt?: string;
  encryptedBlob?: string;
  versions: DocumentVersion[];
  comments: DocumentComment[];
  wordData?: WordDocData;
  excelData?: SpreadsheetData;
  pptData?: PresentationData;
  pdfData?: PdfDocData;
  notesData?: NotesData;
  formData?: FormDocData;
  dbData?: DbDocData;
  diagramData?: DiagramDocData;
  publisherData?: PublisherDocData;
}

export interface CalendarEvent {
  id: string;
  title: string;
  date: string; // YYYY-MM-DD
  startTime: string; // HH:mm
  endTime: string;
  category: 'work' | 'personal' | 'deadline' | 'meeting';
  reminderMinutes: number;
  notes: string;
}

export interface CalendarTask {
  id: string;
  title: string;
  dueDate: string;
  priority: 'low' | 'medium' | 'high';
  completed: boolean;
}

export interface SuiteSettings {
  theme: 'light' | 'dark';
  accentColor: string;
  uiScale: number; // 0.9 | 1 | 1.1
  autosaveSeconds: number;
  offlineAiEnabled: boolean;
  userName: string;
  quickAccessActions: string[];
  lastBackupAt: number | null;
}
