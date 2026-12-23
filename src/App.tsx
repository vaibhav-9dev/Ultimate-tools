import React, { useEffect, useState } from 'react';
import {
  Bot,
  Calculator,
  Calendar,
  FileSpreadsheet,
  FileText,
  HelpCircle,
  Home,
  Moon,
  Plus,
  Presentation,
  Save,
  ScanText,
  Settings,
  ShieldCheck,
  Sun,
  X,
} from 'lucide-react';
import type {
  AppKind,
  CalendarEvent,
  CalendarTask,
  OfficeDocument,
  SuiteSettings,
  WordDocData,
} from './types/office';
import {
  createBlankDocument,
  decryptDocumentPayload,
  DEFAULT_SETTINGS,
  deleteCalendarEvent,
  deleteCalendarTask,
  encryptDocumentPayload,
  listCalendarEvents,
  listCalendarTasks,
  listDocuments,
  loadSettings,
  removeDocumentPermanently,
  saveCalendarEvent,
  saveCalendarTask,
  saveDocument,
  saveSettings,
  seedInitialWorkspaceIfEmpty,
} from './storage/localDb';
import { importPresentationFile, importSpreadsheetFile, importWordFile } from './engines/officeInterop';
import { convertPdfToWordHtml, loadPdfFromFile, uint8ToBase64 } from './engines/pdfEngine';
import { HomeDashboard, KindIcon } from './components/dashboard/HomeDashboard';
import { WordEditor } from './components/word/WordEditor';
import { SpreadsheetEditor } from './components/excel/SpreadsheetEditor';
import { PresentationEditor } from './components/powerpoint/PresentationEditor';
import { PdfStudio } from './components/pdf/PdfStudio';
import {
  CalendarWorkspace,
  DatabaseWorkspace,
  DiagramWorkspace,
  FormsWorkspace,
  MathWorkspace,
  NotesWorkspace,
  OcrWorkspace,
  PublisherWorkspace,
} from './components/tools/ProductivityTools';
import { OfflineAssistantPanel } from './components/assistant/OfflineAssistantPanel';
import { SettingsModal } from './components/settings/SettingsModal';

type ActiveWorkspaceTab =
  | { kind: 'home'; id: 'home'; title: 'Dashboard' }
  | { kind: 'tool'; id: 'calendar' | 'math' | 'ocr'; title: string }
  | { kind: 'doc'; id: string; docId: string };

export default function App() {
  const [docs, setDocs] = useState<OfficeDocument[]>([]);
  const [events, setEvents] = useState<CalendarEvent[]>([]);
  const [tasks, setTasks] = useState<CalendarTask[]>([]);
  const [settings, setSettings] = useState<SuiteSettings>(DEFAULT_SETTINGS);
  const [openTabs, setOpenTabs] = useState<ActiveWorkspaceTab[]>([{ kind: 'home', id: 'home', title: 'Dashboard' }]);
  const [activeTabId, setActiveTabId] = useState<string>('home');
  const [assistantOpen, setAssistantOpen] = useState(false);
  const [modalTab, setModalTab] = useState<'settings' | 'help' | 'qa' | null>(null);
  const [loading, setLoading] = useState(true);
  const [toast, setToast] = useState<string | null>(null);
  const [pendingPdfFile, setPendingPdfFile] = useState<File | null>(null);
  const [pdfChoiceBusy, setPdfChoiceBusy] = useState(false);

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast((cur) => (cur === msg ? null : cur)), 3200);
  };

  const refreshAll = async () => {
    const [d, e, t, s] = await Promise.all([
      listDocuments(),
      listCalendarEvents(),
      listCalendarTasks(),
      loadSettings(),
    ]);
    setDocs(d);
    setEvents(e);
    setTasks(t);
    setSettings(s);
  };

  useEffect(() => {
    (async () => {
      await seedInitialWorkspaceIfEmpty();
      await refreshAll();
      setLoading(false);
    })();
  }, []);

  // Apply Dark Mode & Custom Fluent Accent Color
  useEffect(() => {
    const root = document.documentElement;
    if (settings.theme === 'dark') root.classList.add('dark');
    else root.classList.remove('dark');
    root.style.setProperty('--office-accent', settings.accentColor || '#0f6cbd');
    root.style.fontSize = `${Math.round(16 * (settings.uiScale || 1))}px`;
  }, [settings]);

  const handleUpdateSettings = async (next: SuiteSettings) => {
    setSettings(next);
    await saveSettings(next);
  };

  const handleOpenDoc = async (docId: string) => {
    let target = docs.find((d) => d.id === docId);
    if (!target) return;

    if (target.isEncrypted) {
      const pw = prompt(`"${target.title}" is encrypted. Enter password to unlock:`);
      if (!pw) return;
      try {
        target = await decryptDocumentPayload(target, pw);
        await saveDocument(target);
        setDocs((prev) => prev.map((x) => (x.id === target!.id ? target! : x)));
        showToast('Document unlocked locally.');
      } catch {
        showToast('Incorrect password. Unable to decrypt.');
        return;
      }
    }

    const tabId = `doc-${docId}`;
    setOpenTabs((prev) => (prev.some((t) => t.id === tabId) ? prev : [...prev, { kind: 'doc', id: tabId, docId }]));
    setActiveTabId(tabId);
  };

  const handleCreateDoc = async (kind: AppKind, title?: string, templateId?: string) => {
    const newDoc = createBlankDocument(kind, title, templateId);
    await saveDocument(newDoc);
    setDocs((prev) => [newDoc, ...prev]);
    const tabId = `doc-${newDoc.id}`;
    setOpenTabs((prev) => [...prev, { kind: 'doc', id: tabId, docId: newDoc.id }]);
    setActiveTabId(tabId);
  };

  const handleOpenTool = (toolId: 'calendar' | 'math' | 'ocr') => {
    const title = toolId === 'calendar' ? 'Ultimate Calendar' : toolId === 'math' ? 'Ultimate Math' : 'Offline OCR';
    setOpenTabs((prev) => (prev.some((t) => t.id === toolId) ? prev : [...prev, { kind: 'tool', id: toolId, title }]));
    setActiveTabId(toolId);
  };

  const handleUpdateDoc = async (updated: OfficeDocument) => {
    setDocs((prev) => prev.map((d) => (d.id === updated.id ? updated : d)));
    await saveDocument(updated);
  };

  const handleSaveSnapshot = async (doc: OfficeDocument, label?: string) => {
    const snap = {
      id: `ver-${Date.now()}`,
      label: label || `Revision ${doc.versions.length + 1}`,
      timestamp: Date.now(),
      summary: 'Local checkpoint',
      snapshotJson: JSON.stringify({ wordData: doc.wordData, excelData: doc.excelData, pptData: doc.pptData }),
    };
    const updated: OfficeDocument = { ...doc, versions: [snap, ...doc.versions.slice(0, 19)], updatedAt: Date.now() };
    await handleUpdateDoc(updated);
    showToast(`Saved "${snap.label}" locally.`);
  };

  const handleOpenPdfInWord = async (title: string, wordData: Partial<WordDocData>, sourcePageCount: number) => {
    const cleanTitle = title.replace(/\.pdf$/i, '') || 'PDF Document';
    const created = createBlankDocument('word', cleanTitle);
    created.wordData = { ...created.wordData!, ...wordData };
    await saveDocument(created);
    setDocs((prev) => [created, ...prev]);
    const tabId = `doc-${created.id}`;
    setOpenTabs((prev) => [...prev, { kind: 'doc', id: tabId, docId: created.id }]);
    setActiveTabId(tabId);
    showToast(`Opened "${cleanTitle}" (${sourcePageCount} page${sourcePageCount === 1 ? '' : 's'}) in Ultimate Word for editing.`);
  };

  const handleConfirmPendingPdf = async (mode: 'word' | 'pdf') => {
    const file = pendingPdfFile;
    if (!file) return;
    setPdfChoiceBusy(true);
    try {
      if (mode === 'word') {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const b64 = uint8ToBase64(bytes);
        const res = await convertPdfToWordHtml(b64, { includePageBreaks: true });
        await handleOpenPdfInWord(file.name, res.wordData, res.pageCount);
      } else {
        const pdfData = await loadPdfFromFile(file);
        const created = createBlankDocument('pdf', file.name.replace(/\.pdf$/i, ''));
        created.pdfData = pdfData;
        await saveDocument(created);
        setDocs((prev) => [created, ...prev]);
        const tabId = `doc-${created.id}`;
        setOpenTabs((prev) => [...prev, { kind: 'doc', id: tabId, docId: created.id }]);
        setActiveTabId(tabId);
        showToast(`Opened ${file.name} in PDF Studio.`);
      }
      setPendingPdfFile(null);
    } catch (err) {
      showToast(`Failed to open PDF: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setPdfChoiceBusy(false);
    }
  };

  const handleImportExternalFile = async (file: File) => {
    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    if (ext === 'pdf') {
      setPendingPdfFile(file);
      return;
    }
    try {
      let created: OfficeDocument;
      if (['docx', 'odt', 'rtf', 'txt'].includes(ext)) {
        const res = await importWordFile(file);
        created = createBlankDocument('word', res.title);
        created.wordData = { ...created.wordData!, ...res.data };
      } else if (['xlsx', 'xls', 'ods', 'csv', 'tsv', 'json'].includes(ext)) {
        const res = await importSpreadsheetFile(file);
        created = createBlankDocument('excel', res.title);
        created.excelData = res.data;
      } else if (['pptx', 'odp'].includes(ext)) {
        const res = await importPresentationFile(file);
        created = createBlankDocument('powerpoint', res.title);
        created.pptData = res.data;
      } else {
        showToast(`Unsupported file format: .${ext}`);
        return;
      }
      await saveDocument(created);
      setDocs((prev) => [created, ...prev]);
      const tabId = `doc-${created.id}`;
      setOpenTabs((prev) => [...prev, { kind: 'doc', id: tabId, docId: created.id }]);
      setActiveTabId(tabId);
      showToast(`Imported ${file.name}`);
    } catch (err) {
      showToast(`Import error: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const handleToggleEncrypt = async (target: OfficeDocument) => {
    if (target.isEncrypted) {
      const pw = prompt('Enter password to permanently decrypt this file:');
      if (!pw) return;
      try {
        const dec = await decryptDocumentPayload(target, pw);
        await handleUpdateDoc(dec);
        showToast('Document decrypted.');
      } catch {
        showToast('Incorrect password.');
      }
    } else {
      const pw = prompt('Set an AES-256 encryption password for this document:');
      if (!pw) return;
      const enc = await encryptDocumentPayload(target, pw);
      await handleUpdateDoc(enc);
      setOpenTabs((prev) => prev.filter((t) => !(t.kind === 'doc' && t.docId === target.id)));
      if (activeTabId === `doc-${target.id}`) setActiveTabId('home');
      showToast('Document encrypted with AES-GCM.');
    }
  };

  const activeTab = openTabs.find((t) => t.id === activeTabId) || openTabs[0];
  const activeDoc = activeTab?.kind === 'doc' ? docs.find((d) => d.id === activeTab.docId) || null : null;

  const closeTab = (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    if (id === 'home') return;
    const next = openTabs.filter((t) => t.id !== id);
    setOpenTabs(next);
    if (activeTabId === id) setActiveTabId(next[next.length - 1]?.id || 'home');
  };

  if (loading) {
    return (
      <div className="h-screen flex items-center justify-center bg-slate-50 dark:bg-slate-950 text-slate-600 dark:text-slate-300 text-sm">
        Initializing Ultimate Office local storage...
      </div>
    );
  }

  return (
    <div className="h-screen flex flex-col bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100 overflow-hidden select-none">
      {/* Top Desktop Titlebar + Workspace Tabs + Quick Access Toolbar */}
      <header className="no-print flex items-center justify-between gap-4 px-3 h-10 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 shrink-0">
        <div className="flex items-center gap-3 min-w-0 flex-1">
          <span className="text-sm font-bold tracking-tight whitespace-nowrap shrink-0 text-[var(--office-accent)]">
            Ultimate Office
          </span>

          {/* Workspace Document Tabs */}
          <div className="flex items-center gap-1 overflow-x-auto min-w-0">
            {openTabs.map((t) => {
              const docObj = t.kind === 'doc' ? docs.find((d) => d.id === t.docId) : null;
              const label = t.kind === 'doc' ? docObj?.title || 'Document' : t.title;
              const isActive = t.id === activeTabId;
              return (
                <div
                  key={t.id}
                  onClick={() => setActiveTabId(t.id)}
                  className={`group flex items-center gap-1.5 px-2.5 py-1 rounded-md text-xs cursor-pointer max-w-[190px] shrink-0 transition-colors ${
                    isActive
                      ? 'bg-slate-100 dark:bg-slate-800 text-slate-900 dark:text-white font-medium'
                      : 'text-slate-500 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                  }`}
                >
                  {t.kind === 'home' ? (
                    <Home className="w-3.5 h-3.5 shrink-0" />
                  ) : t.kind === 'doc' && docObj ? (
                    <KindIcon kind={docObj.kind} className="w-3.5 h-3.5 shrink-0" />
                  ) : (
                    <Calendar className="w-3.5 h-3.5 shrink-0" />
                  )}
                  <span className="truncate">{label}</span>
                  {t.id !== 'home' && (
                    <button
                      onClick={(e) => closeTab(t.id, e)}
                      className="opacity-60 hover:opacity-100 p-0.5 rounded"
                      title="Close tab"
                    >
                      <X className="w-3 h-3" />
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>

        {/* Quick Access Toolbar */}
        <div className="flex items-center gap-1 shrink-0">
          {activeDoc && (
            <>
              <input
                value={activeDoc.title}
                onChange={(e) => handleUpdateDoc({ ...activeDoc, title: e.target.value, updatedAt: Date.now() })}
                aria-label="Document Title"
                className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-44 hidden md:block"
              />
              <button
                onClick={() => handleSaveSnapshot(activeDoc)}
                title="Save Snapshot"
                className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
              >
                <Save className="w-4 h-4" />
              </button>
            </>
          )}
          {settings.offlineAiEnabled && (
            <button
              onClick={() => setAssistantOpen((v) => !v)}
              title="Toggle Local Offline Assistant"
              className={`flex items-center gap-1 px-2.5 py-1 rounded text-xs font-medium whitespace-nowrap ${
                assistantOpen ? 'bg-[var(--office-accent)] text-white' : 'hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300'
              }`}
            >
              <Bot className="w-3.5 h-3.5" /> Assistant
            </button>
          )}
          <button
            onClick={() => handleUpdateSettings({ ...settings, theme: settings.theme === 'light' ? 'dark' : 'light' })}
            title="Toggle Light/Dark Mode"
            className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
          >
            {settings.theme === 'light' ? <Moon className="w-4 h-4" /> : <Sun className="w-4 h-4" />}
          </button>
          <button
            onClick={() => setModalTab('qa')}
            title="Run Automated QA Suite"
            className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
          >
            <ShieldCheck className="w-4 h-4" />
          </button>
          <button
            onClick={() => setModalTab('help')}
            title="Offline Help Center"
            className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
          >
            <HelpCircle className="w-4 h-4" />
          </button>
          <button
            onClick={() => setModalTab('settings')}
            title="Suite Settings"
            className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-600 dark:text-slate-300"
          >
            <Settings className="w-4 h-4" />
          </button>
        </div>
      </header>

      {/* Main Shell Body */}
      <div className="flex flex-1 min-h-0 overflow-hidden">
        {/* Left Compact App Launcher Rail */}
        <nav className="no-print w-13 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col items-center py-2.5 gap-2 shrink-0">
          <button
            onClick={() => setActiveTabId('home')}
            title="Dashboard"
            className={`p-2 rounded-lg ${activeTabId === 'home' ? 'bg-sky-50 dark:bg-sky-950/60 text-[var(--office-accent)]' : 'text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800'}`}
          >
            <Home className="w-4.5 h-4.5" />
          </button>
          <div className="w-6 h-px bg-slate-200 dark:bg-slate-800" />
          <button onClick={() => handleCreateDoc('word')} title="New Word Document" className="p-2 rounded-lg text-sky-600 hover:bg-slate-100 dark:hover:bg-slate-800">
            <FileText className="w-4.5 h-4.5" />
          </button>
          <button onClick={() => handleCreateDoc('excel')} title="New Spreadsheet" className="p-2 rounded-lg text-emerald-600 hover:bg-slate-100 dark:hover:bg-slate-800">
            <FileSpreadsheet className="w-4.5 h-4.5" />
          </button>
          <button onClick={() => handleCreateDoc('powerpoint')} title="New Presentation" className="p-2 rounded-lg text-orange-600 hover:bg-slate-100 dark:hover:bg-slate-800">
            <Presentation className="w-4.5 h-4.5" />
          </button>
          <button onClick={() => handleCreateDoc('pdf')} title="New PDF Workspace" className="p-2 rounded-lg text-rose-600 hover:bg-slate-100 dark:hover:bg-slate-800">
            <Plus className="w-4.5 h-4.5" />
          </button>
          <div className="w-6 h-px bg-slate-200 dark:bg-slate-800" />
          <button onClick={() => handleOpenTool('calendar')} title="Ultimate Calendar" className="p-2 rounded-lg text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800">
            <Calendar className="w-4.5 h-4.5" />
          </button>
          <button onClick={() => handleOpenTool('math')} title="Ultimate Math" className="p-2 rounded-lg text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800">
            <Calculator className="w-4.5 h-4.5" />
          </button>
          <button onClick={() => handleOpenTool('ocr')} title="Offline OCR" className="p-2 rounded-lg text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800">
            <ScanText className="w-4.5 h-4.5" />
          </button>
        </nav>

        {/* Active Viewport */}
        <main className="flex-1 min-w-0 min-h-0 overflow-hidden select-text">
          {activeTab?.kind === 'home' && (
            <HomeDashboard
              docs={docs}
              onCreateDoc={handleCreateDoc}
              onOpenDoc={handleOpenDoc}
              onOpenTool={handleOpenTool}
              onImportExternalFile={handleImportExternalFile}
              onTogglePin={(id) => {
                const d = docs.find((x) => x.id === id);
                if (d) handleUpdateDoc({ ...d, pinned: !d.pinned });
              }}
              onToggleFavorite={(id) => {
                const d = docs.find((x) => x.id === id);
                if (d) handleUpdateDoc({ ...d, favorite: !d.favorite });
              }}
              onMoveToTrash={(id) => {
                const d = docs.find((x) => x.id === id);
                if (d) {
                  handleUpdateDoc({ ...d, deletedAt: Date.now() });
                  setOpenTabs((prev) => prev.filter((t) => !(t.kind === 'doc' && t.docId === id)));
                  if (activeTabId === `doc-${id}`) setActiveTabId('home');
                }
              }}
              onRestoreDoc={(id) => {
                const d = docs.find((x) => x.id === id);
                if (d) handleUpdateDoc({ ...d, deletedAt: null });
              }}
              onPermanentDelete={async (id) => {
                await removeDocumentPermanently(id);
                setDocs((prev) => prev.filter((d) => d.id !== id));
              }}
              onToggleEncrypt={handleToggleEncrypt}
              onMoveFolder={(id, folder) => {
                const d = docs.find((x) => x.id === id);
                if (d) handleUpdateDoc({ ...d, folder });
              }}
            />
          )}

          {activeTab?.kind === 'tool' && activeTab.id === 'calendar' && (
            <CalendarWorkspace
              events={events}
              tasks={tasks}
              onSaveEvent={async (ev) => {
                await saveCalendarEvent(ev);
                setEvents(await listCalendarEvents());
              }}
              onDeleteEvent={async (id) => {
                await deleteCalendarEvent(id);
                setEvents(await listCalendarEvents());
              }}
              onSaveTask={async (t) => {
                await saveCalendarTask(t);
                setTasks(await listCalendarTasks());
              }}
              onDeleteTask={async (id) => {
                await deleteCalendarTask(id);
                setTasks(await listCalendarTasks());
              }}
            />
          )}

          {activeTab?.kind === 'tool' && activeTab.id === 'math' && <MathWorkspace />}

          {activeTab?.kind === 'tool' && activeTab.id === 'ocr' && (
            <OcrWorkspace
              onSendToWord={async (title, text) => {
                const d = createBlankDocument('word', title);
                d.wordData!.html = `<h1>${title}</h1><p>${text.replace(/\n/g, '<br/>')}</p>`;
                await saveDocument(d);
                setDocs((prev) => [d, ...prev]);
                const tabId = `doc-${d.id}`;
                setOpenTabs((prev) => [...prev, { kind: 'doc', id: tabId, docId: d.id }]);
                setActiveTabId(tabId);
              }}
            />
          )}

          {activeDoc?.kind === 'word' && (
            <WordEditor
              doc={activeDoc}
              onChange={handleUpdateDoc}
              onSaveSnapshot={(lbl) => handleSaveSnapshot(activeDoc, lbl)}
              userName={settings.userName}
            />
          )}
          {activeDoc?.kind === 'excel' && <SpreadsheetEditor doc={activeDoc} onChange={handleUpdateDoc} />}
          {activeDoc?.kind === 'powerpoint' && <PresentationEditor doc={activeDoc} onChange={handleUpdateDoc} />}
          {activeDoc?.kind === 'pdf' && (
            <PdfStudio doc={activeDoc} onChange={handleUpdateDoc} onOpenInWord={handleOpenPdfInWord} />
          )}
          {activeDoc?.kind === 'notes' && <NotesWorkspace doc={activeDoc} onChange={handleUpdateDoc} />}
          {activeDoc?.kind === 'forms' && <FormsWorkspace doc={activeDoc} onChange={handleUpdateDoc} />}
          {activeDoc?.kind === 'database' && <DatabaseWorkspace doc={activeDoc} onChange={handleUpdateDoc} />}
          {activeDoc?.kind === 'diagram' && <DiagramWorkspace doc={activeDoc} onChange={handleUpdateDoc} />}
          {activeDoc?.kind === 'publisher' && <PublisherWorkspace doc={activeDoc} onChange={handleUpdateDoc} />}
        </main>

        {/* Optional Dockable Offline Assistant */}
        {assistantOpen && settings.offlineAiEnabled && (
          <OfflineAssistantPanel
            activeDoc={activeDoc}
            allDocs={docs}
            onUpdateDoc={handleUpdateDoc}
            onOpenDoc={handleOpenDoc}
            onClose={() => setAssistantOpen(false)}
          />
        )}
      </div>

      {/* Settings / Help / QA Modal */}
      {modalTab && (
        <SettingsModal
          initialTab={modalTab}
          settings={settings}
          onUpdateSettings={handleUpdateSettings}
          onRefreshDocs={refreshAll}
          onClose={() => setModalTab(null)}
        />
      )}

      {/* Word-style PDF Open Choice Modal */}
      {pendingPdfFile && (
        <div className="fixed inset-0 z-50 bg-slate-950/55 flex items-center justify-center p-4">
          <div className="w-full max-w-md rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xl overflow-hidden">
            <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 dark:border-slate-800">
              <div className="min-w-0">
                <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100">Open PDF Document</h3>
                <p className="text-xs text-slate-500 truncate mt-0.5">{pendingPdfFile.name}</p>
              </div>
              <button
                onClick={() => !pdfChoiceBusy && setPendingPdfFile(null)}
                className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
                aria-label="Close"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-3">
              <p className="text-xs text-slate-600 dark:text-slate-300">
                Choose how to open this PDF locally on your device. Nothing is uploaded.
              </p>

              <button
                disabled={pdfChoiceBusy}
                onClick={() => handleConfirmPendingPdf('word')}
                className="w-full text-left p-3.5 rounded-lg border-2 border-[var(--office-accent)] bg-sky-50/70 dark:bg-sky-950/40 hover:bg-sky-50 dark:hover:bg-sky-950/70 transition-colors disabled:opacity-60"
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="text-sm font-semibold text-slate-900 dark:text-white flex items-center gap-2">
                    <FileText className="w-4 h-4 text-[var(--office-accent)]" />
                    Edit in Word
                  </span>
                  <span className="text-[11px] font-medium text-[var(--office-accent)]">Recommended</span>
                </div>
                <p className="text-xs text-slate-600 dark:text-slate-300 mt-1">
                  Reflow headings, paragraphs, bold/italic text, lists, and tables into an editable Word document you can export as DOCX or PDF.
                </p>
              </button>

              <button
                disabled={pdfChoiceBusy}
                onClick={() => handleConfirmPendingPdf('pdf')}
                className="w-full text-left p-3.5 rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors disabled:opacity-60"
              >
                <div className="text-sm font-semibold text-slate-900 dark:text-white flex items-center gap-2">
                  <Plus className="w-4 h-4 text-rose-600" />
                  Open in PDF Studio
                </div>
                <p className="text-xs text-slate-600 dark:text-slate-300 mt-1">
                  Preserve exact visual layout to annotate, sign, organize pages, merge, split, compress, watermark, or convert.
                </p>
              </button>

              <div className="flex items-center justify-between pt-1">
                <span className="text-xs text-slate-500">
                  {pdfChoiceBusy ? 'Processing PDF locally...' : ''}
                </span>
                <button
                  disabled={pdfChoiceBusy}
                  onClick={() => setPendingPdfFile(null)}
                  className="px-3 py-1.5 text-xs font-medium rounded-md border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
                >
                  Cancel
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Subtle Toast Notification */}
      {toast && (
        <div className="fixed bottom-8 right-5 z-50 px-4 py-2 rounded-lg bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-xs font-medium shadow-lg">
          {toast}
        </div>
      )}
    </div>
  );
}
