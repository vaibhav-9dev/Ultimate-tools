import type {
  AppKind,
  CalendarEvent,
  CalendarTask,
  OfficeDocument,
  SuiteSettings,
} from '../types/office';

const DB_NAME = 'ultimate_office_local_db';
const DB_VERSION = 1;
const STORE_DOCS = 'documents';
const STORE_CALENDAR = 'calendar_events';
const STORE_TASKS = 'calendar_tasks';
const STORE_META = 'meta';

export const DEFAULT_SETTINGS: SuiteSettings = {
  theme: 'light',
  accentColor: '#0f6cbd',
  uiScale: 1,
  autosaveSeconds: 5,
  offlineAiEnabled: true,
  userName: 'Local Workspace User',
  quickAccessActions: ['save', 'undo', 'redo', 'export-pdf', 'search'],
  lastBackupAt: null,
};

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_DOCS)) db.createObjectStore(STORE_DOCS, { keyPath: 'id' });
      if (!db.objectStoreNames.contains(STORE_CALENDAR)) db.createObjectStore(STORE_CALENDAR, { keyPath: 'id' });
      if (!db.objectStoreNames.contains(STORE_TASKS)) db.createObjectStore(STORE_TASKS, { keyPath: 'id' });
      if (!db.objectStoreNames.contains(STORE_META)) db.createObjectStore(STORE_META, { keyPath: 'key' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function getAllFromStore<T>(storeName: string): Promise<T[]> {
  const db = await openDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readonly');
    const req = tx.objectStore(storeName).getAll();
    req.onsuccess = () => resolve(req.result as T[]);
    req.onerror = () => reject(req.error);
  });
}

async function putInStore<T>(storeName: string, item: T): Promise<void> {
  const db = await openDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).put(item);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function deleteFromStore(storeName: string, key: string): Promise<void> {
  const db = await openDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function loadSettings(): Promise<SuiteSettings> {
  const db = await openDb();
  return new Promise((resolve) => {
    const tx = db.transaction(STORE_META, 'readonly');
    const req = tx.objectStore(STORE_META).get('settings');
    req.onsuccess = () => {
      resolve(req.result?.value ? { ...DEFAULT_SETTINGS, ...req.result.value } : DEFAULT_SETTINGS);
    };
    req.onerror = () => resolve(DEFAULT_SETTINGS);
  });
}

export async function saveSettings(settings: SuiteSettings): Promise<void> {
  await putInStore(STORE_META, { key: 'settings', value: settings });
}

export async function listDocuments(): Promise<OfficeDocument[]> {
  const docs = await getAllFromStore<OfficeDocument>(STORE_DOCS);
  return docs.sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function saveDocument(doc: OfficeDocument): Promise<void> {
  await putInStore(STORE_DOCS, doc);
}

export async function removeDocumentPermanently(id: string): Promise<void> {
  await deleteFromStore(STORE_DOCS, id);
}

export async function listCalendarEvents(): Promise<CalendarEvent[]> {
  return getAllFromStore<CalendarEvent>(STORE_CALENDAR);
}

export async function saveCalendarEvent(ev: CalendarEvent): Promise<void> {
  await putInStore(STORE_CALENDAR, ev);
}

export async function deleteCalendarEvent(id: string): Promise<void> {
  await deleteFromStore(STORE_CALENDAR, id);
}

export async function listCalendarTasks(): Promise<CalendarTask[]> {
  return getAllFromStore<CalendarTask>(STORE_TASKS);
}

export async function saveCalendarTask(t: CalendarTask): Promise<void> {
  await putInStore(STORE_TASKS, t);
}

export async function deleteCalendarTask(id: string): Promise<void> {
  await deleteFromStore(STORE_TASKS, id);
}

// WebCrypto AES-GCM Document Encryption (100% Offline Local Security)
async function deriveAesKey(password: string, saltBytes: Uint8Array): Promise<CryptoKey> {
  const enc = new TextEncoder();
  const keyMaterial = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt: saltBytes.buffer as ArrayBuffer, iterations: 100000, hash: 'SHA-256' },
    keyMaterial,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

export async function encryptDocumentPayload(doc: OfficeDocument, password: string): Promise<OfficeDocument> {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const key = await deriveAesKey(password, salt);
  const payload = JSON.stringify({
    wordData: doc.wordData,
    excelData: doc.excelData,
    pptData: doc.pptData,
    pdfData: doc.pdfData,
    notesData: doc.notesData,
    formData: doc.formData,
    dbData: doc.dbData,
    diagramData: doc.diagramData,
    publisherData: doc.publisherData,
  });
  const cipher = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, new TextEncoder().encode(payload));
  const packed = new Uint8Array(iv.length + cipher.byteLength);
  packed.set(iv, 0);
  packed.set(new Uint8Array(cipher), iv.length);
  return {
    ...doc,
    isEncrypted: true,
    passwordSalt: btoa(String.fromCharCode(...salt)),
    encryptedBlob: btoa(String.fromCharCode(...packed)),
    wordData: undefined,
    excelData: undefined,
    pptData: undefined,
    pdfData: undefined,
    notesData: undefined,
    formData: undefined,
    dbData: undefined,
    diagramData: undefined,
    publisherData: undefined,
  };
}

export async function decryptDocumentPayload(doc: OfficeDocument, password: string): Promise<OfficeDocument> {
  if (!doc.isEncrypted || !doc.passwordSalt || !doc.encryptedBlob) return doc;
  const salt = Uint8Array.from(atob(doc.passwordSalt), (c) => c.charCodeAt(0));
  const packed = Uint8Array.from(atob(doc.encryptedBlob), (c) => c.charCodeAt(0));
  const iv = packed.slice(0, 12);
  const cipher = packed.slice(12);
  const key = await deriveAesKey(password, salt);
  const plainBuf = await crypto.subtle.decrypt({ name: 'AES-GCM', iv }, key, cipher);
  const parsed = JSON.parse(new TextDecoder().decode(plainBuf));
  return {
    ...doc,
    ...parsed,
    isEncrypted: false,
    passwordSalt: undefined,
    encryptedBlob: undefined,
  };
}

export async function exportWorkspaceBackup(): Promise<void> {
  const [documents, events, tasks, settings] = await Promise.all([
    listDocuments(),
    listCalendarEvents(),
    listCalendarTasks(),
    loadSettings(),
  ]);
  const archive = {
    format: 'ultimate-office-backup-v1',
    exportedAt: Date.now(),
    documents,
    events,
    tasks,
    settings,
  };
  const blob = new Blob([JSON.stringify(archive, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `UltimateOffice_Backup_${new Date().toISOString().slice(0, 10)}.uobak`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function importWorkspaceBackup(file: File): Promise<number> {
  const raw = JSON.parse(await file.text());
  if (raw?.format !== 'ultimate-office-backup-v1' || !Array.isArray(raw.documents)) {
    throw new Error('Invalid Ultimate Office backup archive.');
  }
  for (const d of raw.documents as OfficeDocument[]) await saveDocument(d);
  for (const e of (raw.events || []) as CalendarEvent[]) await saveCalendarEvent(e);
  for (const t of (raw.tasks || []) as CalendarTask[]) await saveCalendarTask(t);
  return raw.documents.length;
}

export function createBlankDocument(kind: AppKind, title?: string, templateId?: string): OfficeDocument {
  const now = Date.now();
  const id = `doc-${now}-${Math.random().toString(36).slice(2, 7)}`;

  const base: OfficeDocument = {
    id,
    title: title || defaultTitleForKind(kind),
    kind,
    folder: 'My Documents',
    pinned: false,
    favorite: false,
    deletedAt: null,
    createdAt: now,
    updatedAt: now,
    versions: [],
    comments: [],
  };

  if (kind === 'word') {
    const html =
      templateId === 'resume'
        ? `<h1>Alex Mercer</h1><p><strong>Principal Systems Engineer</strong> · Seattle, WA · alex.mercer@local.dev</p><h2>Professional Summary</h2><p>Architect with 10+ years designing resilient, offline-first desktop platforms, storage engines, and high-throughput analytical tooling.</p><h2>Experience</h2><p><strong>Northwind Software</strong> — Staff Architect (2022–Present)</p><ul><li>Led migration of core document engines to modular local-first architecture.</li><li>Reduced cold-start latency by 44% across enterprise workstations.</li></ul><h2>Education</h2><p>B.S. Computer Science, University of Washington</p>`
        : templateId === 'business-letter'
        ? `<p style="text-align:right">${new Date().toLocaleDateString()}</p><p><strong>To: Operations Leadership</strong><br/>Contoso Manufacturing Group</p><h2>Quarterly Operations Review</h2><p>Dear Team,</p><p>Please find enclosed the updated production efficiency report and capacity forecast for the upcoming fiscal quarter. All regional sites remained within target tolerance.</p><p>Sincerely,<br/><strong>Operations Desk</strong></p>`
        : templateId === 'meeting-notes'
        ? `<h1>Project Sync — Meeting Minutes</h1><p><strong>Date:</strong> ${new Date().toLocaleDateString()} &nbsp;|&nbsp; <strong>Facilitator:</strong> Team Lead</p><h2>Agenda</h2><ol><li>Review milestone deliverables</li><li>Spreadsheet model audit</li><li>Release packaging checklist</li></ol><h2>Action Items</h2><table style="width:100%;border-collapse:collapse;margin:10px 0"><tr><td style="border:1px solid #cbd5e1;padding:6px;background:#f8fafc"><strong>Owner</strong></td><td style="border:1px solid #cbd5e1;padding:6px;background:#f8fafc"><strong>Action</strong></td><td style="border:1px solid #cbd5e1;padding:6px;background:#f8fafc"><strong>Due</strong></td></tr><tr><td style="border:1px solid #cbd5e1;padding:6px">Engineering</td><td style="border:1px solid #cbd5e1;padding:6px">Finalize regression test suite</td><td style="border:1px solid #cbd5e1;padding:6px">Friday</td></tr></table>`
        : `<h1>${title || 'Untitled Document'}</h1><p>Start writing your document here. Use the ribbon above to format typography, insert tables, manage headers &amp; footers, track changes, or export directly to DOCX, ODT, RTF, or PDF.</p>`;
    base.wordData = {
      html,
      pageSize: 'A4',
      orientation: 'portrait',
      marginsMm: { top: 22, right: 22, bottom: 22, left: 22 },
      columns: 1,
      headerText: '',
      footerText: '',
      showPageNumbers: true,
      watermarkText: '',
      pageBgColor: '#ffffff',
      lineSpacing: 1.5,
      trackChanges: false,
      trackedChanges: [],
      footnotes: [],
      endnotes: [],
      protectedReadOnly: false,
      zoom: 100,
      mailMergeHeaders: ['FirstName', 'Company', 'Role'],
      mailMergeRows: [
        { FirstName: 'Jordan', Company: 'Northwind Traders', Role: 'Director' },
        { FirstName: 'Priya', Company: 'Fabrikam Labs', Role: 'VP Operations' },
      ],
    };
  } else if (kind === 'excel') {
    const isBudget = templateId === 'budget';
    const cells: Record<string, { raw: string; style?: Record<string, unknown> }> = isBudget
      ? {
          A1: { raw: 'Category', style: { bold: true, bgColor: '#e2e8f0' } },
          B1: { raw: 'Q1 Budget', style: { bold: true, bgColor: '#e2e8f0', align: 'right' } },
          C1: { raw: 'Q1 Actual', style: { bold: true, bgColor: '#e2e8f0', align: 'right' } },
          D1: { raw: 'Variance', style: { bold: true, bgColor: '#e2e8f0', align: 'right' } },
          E1: { raw: 'Status', style: { bold: true, bgColor: '#e2e8f0', align: 'center' } },
          A2: { raw: 'Infrastructure' },
          B2: { raw: '24000', style: { numberFormat: 'currency' } },
          C2: { raw: '21850', style: { numberFormat: 'currency' } },
          D2: { raw: '=B2-C2', style: { numberFormat: 'currency' } },
          E2: { raw: '=IF(D2>=0,"Under Budget","Over Budget")', style: { align: 'center' } },
          A3: { raw: 'Engineering' },
          B3: { raw: '68000', style: { numberFormat: 'currency' } },
          C3: { raw: '69400', style: { numberFormat: 'currency' } },
          D3: { raw: '=B3-C3', style: { numberFormat: 'currency' } },
          E3: { raw: '=IF(D3>=0,"Under Budget","Over Budget")', style: { align: 'center' } },
          A4: { raw: 'Marketing' },
          B4: { raw: '18500', style: { numberFormat: 'currency' } },
          C4: { raw: '16200', style: { numberFormat: 'currency' } },
          D4: { raw: '=B4-C4', style: { numberFormat: 'currency' } },
          E4: { raw: '=IF(D4>=0,"Under Budget","Over Budget")', style: { align: 'center' } },
          A5: { raw: 'Operations' },
          B5: { raw: '14000', style: { numberFormat: 'currency' } },
          C5: { raw: '13100', style: { numberFormat: 'currency' } },
          D5: { raw: '=B5-C5', style: { numberFormat: 'currency' } },
          E5: { raw: '=IF(D5>=0,"Under Budget","Over Budget")', style: { align: 'center' } },
          A6: { raw: 'Total', style: { bold: true, borderTop: true } },
          B6: { raw: '=SUM(B2:B5)', style: { bold: true, numberFormat: 'currency', borderTop: true } },
          C6: { raw: '=SUM(C2:C5)', style: { bold: true, numberFormat: 'currency', borderTop: true } },
          D6: { raw: '=SUM(D2:D5)', style: { bold: true, numberFormat: 'currency', borderTop: true } },
          E6: { raw: '=IF(D6>=0,"Net Savings","Net Deficit")', style: { bold: true, align: 'center', borderTop: true } },
        }
      : {
          A1: { raw: 'Item', style: { bold: true, bgColor: '#f1f5f9' } },
          B1: { raw: 'Units', style: { bold: true, bgColor: '#f1f5f9', align: 'right' } },
          C1: { raw: 'Unit Price', style: { bold: true, bgColor: '#f1f5f9', align: 'right' } },
          D1: { raw: 'Total', style: { bold: true, bgColor: '#f1f5f9', align: 'right' } },
          A2: { raw: 'Desktop License' },
          B2: { raw: '25' },
          C2: { raw: '149', style: { numberFormat: 'currency' } },
          D2: { raw: '=B2*C2', style: { numberFormat: 'currency' } },
          A3: { raw: 'Enterprise Support' },
          B3: { raw: '10' },
          C3: { raw: '299', style: { numberFormat: 'currency' } },
          D3: { raw: '=B3*C3', style: { numberFormat: 'currency' } },
          A4: { raw: 'Grand Total', style: { bold: true } },
          D4: { raw: '=SUM(D2:D3)', style: { bold: true, numberFormat: 'currency' } },
        };

    base.excelData = {
      sheets: [
        {
          id: 'sheet-1',
          name: isBudget ? 'Budget Summary' : 'Sheet1',
          cells: cells as OfficeDocument['excelData'] extends infer T ? T extends { sheets: { cells: infer C }[] } ? C : never : never,
          colWidths: { 0: 165, 1: 120, 2: 120, 3: 120, 4: 130 },
          rowHeights: {},
          hiddenRows: [],
          hiddenCols: [],
          freezeRow: 1,
          freezeCol: 0,
          merges: [],
          conditionalRules: [],
          charts: isBudget
            ? [
                {
                  id: 'chart-1',
                  title: 'Q1 Budget vs Actual Spend',
                  type: 'column',
                  dataRange: 'A1:C5',
                  showLegend: true,
                  showGrid: true,
                },
              ]
            : [],
          protected: false,
          rowCount: 100,
          colCount: 26,
        },
      ],
      activeSheetId: 'sheet-1',
      namedRanges: {},
      workbookProtected: false,
      scenarios: [],
    };
  } else if (kind === 'powerpoint') {
    base.pptData = {
      themeName: 'Executive Slate',
      masterTitleColor: '#0f172a',
      masterBodyColor: '#334155',
      masterBg: '#ffffff',
      showGrid: false,
      showGuides: true,
      showRuler: false,
      slides: [
        {
          id: 'slide-1',
          layout: 'title',
          background: '#0f172a',
          transition: 'fade',
          transitionDurationMs: 450,
          notes: 'Welcome attendees and introduce the quarterly roadmap.',
          elements: [
            {
              id: 'el-1',
              type: 'text',
              x: 80,
              y: 165,
              width: 800,
              height: 90,
              zIndex: 1,
              text: title || 'Executive Presentation',
              fontSize: 44,
              fontWeight: 'bold',
              textColor: '#f8fafc',
              textAlign: 'left',
              animation: 'fade-in',
            },
            {
              id: 'el-2',
              type: 'text',
              x: 80,
              y: 270,
              width: 720,
              height: 56,
              zIndex: 2,
              text: 'Offline-first strategic briefing prepared in Ultimate PowerPoint',
              fontSize: 20,
              textColor: '#94a3b8',
              textAlign: 'left',
              animation: 'fly-in',
            },
          ],
        },
        {
          id: 'slide-2',
          layout: 'title-content',
          background: '#ffffff',
          transition: 'slide',
          transitionDurationMs: 450,
          notes: 'Walk through the three core operational milestones.',
          elements: [
            {
              id: 'el-3',
              type: 'text',
              x: 64,
              y: 44,
              width: 832,
              height: 60,
              zIndex: 1,
              text: 'Key Operational Highlights',
              fontSize: 32,
              fontWeight: 'bold',
              textColor: '#0f172a',
              textAlign: 'left',
            },
            {
              id: 'el-4',
              type: 'text',
              x: 64,
              y: 132,
              width: 440,
              height: 310,
              zIndex: 2,
              text: '• Zero-cloud local storage & encryption\n• Native DOCX, XLSX & PPTX interoperability\n• High-speed formula recalculation engine\n• Print-ready PDF & PNG slide exports',
              fontSize: 19,
              textColor: '#334155',
              textAlign: 'left',
            },
            {
              id: 'el-5',
              type: 'chart',
              x: 525,
              y: 128,
              width: 375,
              height: 310,
              zIndex: 3,
              chartConfig: {
                type: 'column',
                title: 'Quarterly Output Index',
                labels: ['Q1', 'Q2', 'Q3', 'Q4'],
                series: [
                  { name: 'Target', values: [72, 80, 88, 95], color: '#94a3b8' },
                  { name: 'Actual', values: [78, 86, 94, 104], color: '#0f6cbd' },
                ],
              },
            },
          ],
        },
      ],
    };
  } else if (kind === 'notes') {
    base.notesData = {
      activePageId: 'note-1',
      pages: [
        {
          id: 'note-1',
          notebook: 'General',
          title: 'Quick Architecture Notes',
          tags: ['planning', 'offline'],
          bodyHtml: '<p>Capture structured thoughts, checklists, and meeting notes locally.</p>',
          checklist: [
            { id: 'c1', text: 'Verify offline local backups', done: true },
            { id: 'c2', text: 'Review Q4 budget workbook', done: false },
          ],
          updatedAt: now,
        },
      ],
    };
  } else if (kind === 'forms') {
    base.formData = {
      description: 'Offline fillable intake & inspection checklist.',
      fields: [
        { id: 'f1', label: 'Full Name', type: 'text', required: true, placeholder: 'Enter respondent name' },
        { id: 'f2', label: 'Department', type: 'select', required: true, options: ['Operations', 'Engineering', 'Finance', 'HR'] },
        { id: 'f3', label: 'Inspection Date', type: 'date', required: false },
        { id: 'f4', label: 'Compliance Verified', type: 'checkbox', required: false },
      ],
      responses: [],
    };
  } else if (kind === 'database') {
    base.dbData = {
      tableName: title || 'Inventory_Records',
      columns: [
        { id: 'col-1', name: 'SKU', type: 'text' },
        { id: 'col-2', name: 'Item Name', type: 'text' },
        { id: 'col-3', name: 'Category', type: 'select', options: ['Hardware', 'Software', 'Supplies'] },
        { id: 'col-4', name: 'Quantity', type: 'number' },
        { id: 'col-5', name: 'Active', type: 'boolean' },
      ],
      rows: [
        { 'col-1': 'HW-104', 'col-2': 'Workstation Dock', 'col-3': 'Hardware', 'col-4': 18, 'col-5': true },
        { 'col-1': 'SW-201', 'col-2': 'Offline Office License', 'col-3': 'Software', 'col-4': 120, 'col-5': true },
      ],
    };
  } else if (kind === 'diagram') {
    base.diagramData = {
      mode: 'flowchart',
      nodes: [
        { id: 'n1', label: 'Start Request', kind: 'start', x: 100, y: 180, width: 140, height: 54, color: '#0f6cbd' },
        { id: 'n2', label: 'Validate Locally', kind: 'decision', x: 320, y: 170, width: 150, height: 74, color: '#d97706' },
        { id: 'n3', label: 'Commit to Storage', kind: 'process', x: 560, y: 180, width: 160, height: 54, color: '#16a34a' },
      ],
      edges: [
        { id: 'e1', from: 'n1', to: 'n2', label: 'Input' },
        { id: 'e2', from: 'n2', to: 'n3', label: 'Valid' },
      ],
    };
  } else if (kind === 'publisher') {
    base.publisherData = {
      preset: 'flyer',
      background: '#ffffff',
      elements: [
        {
          id: 'pub-1',
          type: 'shape',
          shapeKind: 'rect',
          x: 0,
          y: 0,
          width: 794,
          height: 150,
          zIndex: 1,
          fillColor: '#0f172a',
          text: '',
        },
        {
          id: 'pub-2',
          type: 'text',
          x: 48,
          y: 42,
          width: 700,
          height: 80,
          zIndex: 2,
          text: title || 'ANNUAL PRODUCTIVITY SUMMIT',
          fontSize: 32,
          fontWeight: 'bold',
          textColor: '#ffffff',
        },
        {
          id: 'pub-3',
          type: 'text',
          x: 48,
          y: 190,
          width: 690,
          height: 220,
          zIndex: 3,
          text: 'Design print-ready flyers, brochures, newsletters, and business cards completely offline.\n\n• Custom typography and layout blocks\n• High-contrast vector shapes\n• Instant PDF export for commercial print',
          fontSize: 18,
          textColor: '#1e293b',
        },
      ],
    };
  } else if (kind === 'pdf') {
    base.pdfData = {
      fileName: `${title || 'Document'}.pdf`,
      pageCount: 2,
      pageLabels: ['Page 1', 'Page 2'],
      rotations: {},
      annotations: [],
    };
  }

  return base;
}

function defaultTitleForKind(kind: AppKind): string {
  switch (kind) {
    case 'word': return 'Untitled Document';
    case 'excel': return 'Untitled Workbook';
    case 'powerpoint': return 'Untitled Presentation';
    case 'pdf': return 'PDF Workspace';
    case 'notes': return 'Workspace Notebook';
    case 'forms': return 'Data Intake Form';
    case 'database': return 'Local Data Table';
    case 'diagram': return 'System Flowchart';
    case 'publisher': return 'Print Publication';
    default: return 'Workspace Item';
  }
}

export async function seedInitialWorkspaceIfEmpty(): Promise<void> {
  const existing = await listDocuments();
  if (existing.length > 0) return;

  const doc1 = createBlankDocument('word', '2026 Enterprise Operations Handbook', 'meeting-notes');
  doc1.pinned = true;
  doc1.favorite = true;
  doc1.folder = 'Operations';
  doc1.wordData!.html = `<h1>2026 Enterprise Operations Handbook</h1>
<p><strong>Classification:</strong> Internal Offline Record &nbsp;|&nbsp; <strong>Owner:</strong> Operations Architecture</p>
<h2>1. Executive Overview</h2>
<p>This handbook establishes standardized workflows for local-first document creation, financial modeling, and executive reporting without external cloud dependencies. Every file edited within Ultimate Office is stored in encrypted-ready local storage with automatic version snapshots.</p>
<h2>2. Quarterly Performance Targets</h2>
<table style="width:100%;border-collapse:collapse;margin:12px 0">
  <tr>
    <td style="border:1px solid #cbd5e1;padding:8px;background:#f1f5f9"><strong>Division</strong></td>
    <td style="border:1px solid #cbd5e1;padding:8px;background:#f1f5f9"><strong>Throughput Target</strong></td>
    <td style="border:1px solid #cbd5e1;padding:8px;background:#f1f5f9"><strong>SLA Compliance</strong></td>
  </tr>
  <tr>
    <td style="border:1px solid #cbd5e1;padding:8px">North America</td>
    <td style="border:1px solid #cbd5e1;padding:8px">98.4%</td>
    <td style="border:1px solid #cbd5e1;padding:8px">Verified</td>
  </tr>
  <tr>
    <td style="border:1px solid #cbd5e1;padding:8px">EMEA</td>
    <td style="border:1px solid #cbd5e1;padding:8px">96.8%</td>
    <td style="border:1px solid #cbd5e1;padding:8px">Verified</td>
  </tr>
</table>
<h2>3. Review &amp; Compliance Notes</h2>
<p>Before distributing reports externally, export to PDF/A or password-protected DOCX from the File ribbon. Track changes and reviewer comments remain isolated to your workstation.</p>`;

  const doc2 = createBlankDocument('excel', 'FY2026 Regional Financial Model', 'budget');
  doc2.pinned = true;
  doc2.folder = 'Finance';

  const doc3 = createBlankDocument('powerpoint', 'Q4 Architecture & Strategy Deck');
  doc3.favorite = true;
  doc3.folder = 'Presentations';

  const doc4 = createBlankDocument('diagram', 'Local-First Storage Architecture');
  doc4.folder = 'Engineering';

  const doc5 = createBlankDocument('notes', 'Engineering & Release Checklist');
  doc5.folder = 'Personal';

  const doc6 = createBlankDocument('database', 'Asset & License Registry');
  doc6.folder = 'Operations';

  await Promise.all([
    saveDocument(doc1),
    saveDocument(doc2),
    saveDocument(doc3),
    saveDocument(doc4),
    saveDocument(doc5),
    saveDocument(doc6),
  ]);

  const today = new Date().toISOString().slice(0, 10);
  await saveCalendarEvent({
    id: 'ev-1',
    title: 'Quarterly Budget Audit',
    date: today,
    startTime: '10:00',
    endTime: '11:00',
    category: 'work',
    reminderMinutes: 15,
    notes: 'Review FY2026 Regional Financial Model variances.',
  });
  await saveCalendarTask({
    id: 'task-1',
    title: 'Export signed PDF compliance packet',
    dueDate: today,
    priority: 'high',
    completed: false,
  });
}
