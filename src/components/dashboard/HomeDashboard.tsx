import React, { useMemo, useRef, useState } from 'react';
import {
  BookOpen,
  Calculator,
  Calendar,
  Database,
  Download,
  FileCheck2,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  GitBranch,
  Lock,
  Newspaper,
  Pin,
  Presentation,
  RotateCcw,
  ScanText,
  Search,
  Star,
  Trash2,
  Unlock,
  Upload,
} from 'lucide-react';
import type { AppKind, OfficeDocument } from '../../types/office';

interface HomeDashboardProps {
  docs: OfficeDocument[];
  onCreateDoc: (kind: AppKind, title?: string, templateId?: string) => void;
  onOpenDoc: (id: string) => void;
  onOpenTool: (kind: 'calendar' | 'math' | 'ocr') => void;
  onImportExternalFile: (file: File) => void;
  onTogglePin: (id: string) => void;
  onToggleFavorite: (id: string) => void;
  onMoveToTrash: (id: string) => void;
  onRestoreDoc: (id: string) => void;
  onPermanentDelete: (id: string) => void;
  onToggleEncrypt: (doc: OfficeDocument) => void;
  onMoveFolder: (id: string, folder: string) => void;
}

type FilterView = 'all' | 'recent' | 'pinned' | 'favorites' | 'templates' | 'explorer' | 'trash';

const TEMPLATES: { id: string; kind: AppKind; title: string; subtitle: string; tplId?: string }[] = [
  { id: 't1', kind: 'word', title: 'Executive Meeting Minutes', subtitle: 'Agenda, attendees & action items table', tplId: 'meeting-notes' },
  { id: 't2', kind: 'word', title: 'Technical Resume', subtitle: 'Clean single-column CV layout', tplId: 'resume' },
  { id: 't3', kind: 'word', title: 'Operations Formal Letter', subtitle: 'Business correspondence with letterhead', tplId: 'business-letter' },
  { id: 't4', kind: 'excel', title: 'Quarterly Budget & Variance', subtitle: 'Live SUM, IF & variance column chart', tplId: 'budget' },
  { id: 't5', kind: 'powerpoint', title: 'Executive Strategy Deck', subtitle: 'Title, KPI highlights & embedded chart' },
  { id: 't6', kind: 'forms', title: 'Compliance Intake Form', subtitle: 'Fillable fields with CSV response export' },
  { id: 't7', kind: 'diagram', title: 'System Process Flowchart', subtitle: 'Nodes, decisions & directional arrows' },
  { id: 't8', kind: 'publisher', title: 'Event Flyer Layout', subtitle: 'Print-ready PDF poster & announcement' },
];

export const KIND_LABEL: Record<AppKind, string> = {
  word: 'Word',
  excel: 'Excel',
  powerpoint: 'PowerPoint',
  pdf: 'PDF',
  notes: 'Notes',
  forms: 'Forms',
  database: 'Database',
  calendar: 'Calendar',
  diagram: 'Diagram',
  publisher: 'Publisher',
  math: 'Math',
  ocr: 'OCR',
  files: 'Files',
};

export function KindIcon({ kind, className = 'w-4 h-4' }: { kind: AppKind; className?: string }) {
  switch (kind) {
    case 'word': return <FileText className={`${className} text-sky-600 dark:text-sky-400`} />;
    case 'excel': return <FileSpreadsheet className={`${className} text-emerald-600 dark:text-emerald-400`} />;
    case 'powerpoint': return <Presentation className={`${className} text-orange-600 dark:text-orange-400`} />;
    case 'pdf': return <FileText className={`${className} text-rose-600 dark:text-rose-400`} />;
    case 'notes': return <BookOpen className={`${className} text-violet-600 dark:text-violet-400`} />;
    case 'forms': return <FileCheck2 className={`${className} text-teal-600 dark:text-teal-400`} />;
    case 'database': return <Database className={`${className} text-indigo-600 dark:text-indigo-400`} />;
    case 'calendar': return <Calendar className={`${className} text-sky-600 dark:text-sky-400`} />;
    case 'diagram': return <GitBranch className={`${className} text-amber-600 dark:text-amber-400`} />;
    case 'publisher': return <Newspaper className={`${className} text-pink-600 dark:text-pink-400`} />;
    case 'math': return <Calculator className={`${className} text-cyan-600 dark:text-cyan-400`} />;
    case 'ocr': return <ScanText className={`${className} text-lime-600 dark:text-lime-400`} />;
    default: return <FolderOpen className={`${className} text-slate-500`} />;
  }
}

export const HomeDashboard: React.FC<HomeDashboardProps> = ({
  docs,
  onCreateDoc,
  onOpenDoc,
  onOpenTool,
  onImportExternalFile,
  onTogglePin,
  onToggleFavorite,
  onMoveToTrash,
  onRestoreDoc,
  onPermanentDelete,
  onToggleEncrypt,
  onMoveFolder,
}) => {
  const [filter, setFilter] = useState<FilterView>('all');
  const [query, setQuery] = useState('');
  const [selectedFolder, setSelectedFolder] = useState<string>('All');
  const [installers, setInstallers] = useState<{ name: string; sizeBytes: number; sizeMb: string; kind: string }[]>([]);
  const [dlProgress, setDlProgress] = useState<{ name: string; pct: number } | null>(null);
  const [dlError, setDlError] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);

  React.useEffect(() => {
    fetch('/api/installers')
      .then((r) => (r.ok ? r.json() : { installers: [] }))
      .then((d) => {
        if (Array.isArray(d?.installers)) setInstallers(d.installers);
      })
      .catch(() => {});
  }, []);

  const handleDownloadInstaller = async (inst: { name: string; sizeBytes: number }) => {
    setDlError(null);
    setDlProgress({ name: inst.name, pct: 0 });
    try {
      const chunkSize = 8 * 1024 * 1024;
      const parts: ArrayBuffer[] = [];
      let offset = 0;
      while (offset < inst.sizeBytes) {
        const res = await fetch(
          `/api/installers/chunk/${encodeURIComponent(inst.name)}?offset=${offset}&length=${chunkSize}`
        );
        if (!res.ok) throw new Error(`Download failed (${res.status})`);
        const buf = await res.arrayBuffer();
        parts.push(buf);
        offset += buf.byteLength;
        setDlProgress({ name: inst.name, pct: Math.min(100, Math.round((offset / inst.sizeBytes) * 100)) });
      }
      const blob = new Blob(parts, { type: 'application/octet-stream' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = inst.name;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    } catch (err) {
      setDlError(err instanceof Error ? err.message : 'Download failed');
    } finally {
      setDlProgress(null);
    }
  };

  const activeDocs = useMemo(() => docs.filter((d) => !d.deletedAt), [docs]);
  const trashedDocs = useMemo(() => docs.filter((d) => Boolean(d.deletedAt)), [docs]);
  const folders = useMemo(() => ['All', ...Array.from(new Set(activeDocs.map((d) => d.folder || 'My Documents')))], [activeDocs]);

  const displayedDocs = useMemo(() => {
    let list = filter === 'trash' ? trashedDocs : activeDocs;
    if (filter === 'pinned') list = list.filter((d) => d.pinned);
    if (filter === 'favorites') list = list.filter((d) => d.favorite);
    if (filter === 'explorer' && selectedFolder !== 'All') list = list.filter((d) => (d.folder || 'My Documents') === selectedFolder);
    if (query.trim()) {
      const q = query.toLowerCase();
      list = list.filter(
        (d) =>
          d.title.toLowerCase().includes(q) ||
          KIND_LABEL[d.kind].toLowerCase().includes(q) ||
          (d.folder || '').toLowerCase().includes(q)
      );
    }
    return [...list].sort((a, b) => Number(b.pinned) - Number(a.pinned) || b.updatedAt - a.updatedAt);
  }, [activeDocs, trashedDocs, filter, selectedFolder, query]);

  return (
    <div className="h-full overflow-y-auto bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input
        ref={fileRef}
        type="file"
        accept=".docx,.odt,.rtf,.txt,.xlsx,.xls,.ods,.csv,.tsv,.json,.pptx,.odp,.pdf"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onImportExternalFile(f);
          e.target.value = '';
        }}
      />

      <div className="max-w-6xl mx-auto px-6 py-7 space-y-7">
        {/* Top Welcome & Search Row */}
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div>
            <h1 className="text-2xl font-semibold tracking-tight">Ultimate Office Workspace</h1>
            <p className="text-xs text-slate-500 mt-0.5">
              Offline local suite · {activeDocs.length} local files · Zero cloud dependency
            </p>
          </div>
          <div className="flex items-center gap-2.5">
            <div className="flex items-center gap-2 px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 w-72 text-xs">
              <Search className="w-4 h-4 text-slate-400 shrink-0" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="Search all local documents..."
                className="w-full bg-transparent outline-none"
              />
            </div>
            <button
              onClick={() => fileRef.current?.click()}
              className="flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-[var(--office-accent)] text-white text-xs font-medium whitespace-nowrap hover:opacity-95"
            >
              <Upload className="w-3.5 h-3.5" /> Open Local File
            </button>
          </div>
        </div>

        {installers.length > 0 && (
          <div className="p-3.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-wrap items-center justify-between gap-3">
            <div>
              <div className="text-xs font-semibold">Windows x64 Desktop Executable Ready</div>
              <div className="text-[11px] text-slate-500">
                {dlProgress
                  ? `Downloading ${dlProgress.name}... ${dlProgress.pct}%`
                  : dlError
                  ? `Error: ${dlError}`
                  : 'Download and run directly on any Windows 10 or Windows 11 laptop (100% offline).'}
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {installers.map((inst) => (
                <button
                  key={inst.name}
                  disabled={Boolean(dlProgress)}
                  onClick={() => handleDownloadInstaller(inst)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md bg-[var(--office-accent)] text-white text-xs font-medium whitespace-nowrap hover:opacity-95 disabled:opacity-60"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>
                    {dlProgress?.name === inst.name
                      ? `Downloading ${dlProgress.pct}%...`
                      : `Download ${inst.kind} (${inst.sizeMb} MB)`}
                  </span>
                </button>
              ))}
            </div>
          </div>
        )}

        {/* Create New Suite Apps Strip */}
        <section className="space-y-2.5">
          <h2 className="text-xs font-semibold uppercase tracking-wider text-slate-500">Create New</h2>
          <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-2.5">
            {(
              [
                { kind: 'word', label: 'Word Document', sub: 'DOCX, ODT, PDF' },
                { kind: 'excel', label: 'Spreadsheet', sub: 'XLSX, Formulas, Charts' },
                { kind: 'powerpoint', label: 'Presentation', sub: 'PPTX, Slide Show' },
                { kind: 'pdf', label: 'PDF Studio', sub: 'Annotate, Merge, Sign' },
                { kind: 'notes', label: 'Notes', sub: 'Notebooks & Tasks' },
                { kind: 'diagram', label: 'Diagram', sub: 'Flowcharts & Org' },
                { kind: 'database', label: 'Database', sub: 'Local Tables & JSON' },
                { kind: 'forms', label: 'Forms', sub: 'Fillable & Print' },
                { kind: 'publisher', label: 'Publisher', sub: 'Flyers & Print PDF' },
              ] as const
            ).map((item) => (
              <button
                key={item.kind}
                onClick={() => onCreateDoc(item.kind)}
                className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[var(--office-accent)] text-left transition-colors flex flex-col gap-1.5"
              >
                <KindIcon kind={item.kind} className="w-5 h-5" />
                <div className="text-xs font-semibold">{item.label}</div>
                <div className="text-[11px] text-slate-500">{item.sub}</div>
              </button>
            ))}

            <button
              onClick={() => onOpenTool('calendar')}
              className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[var(--office-accent)] text-left transition-colors flex flex-col gap-1.5"
            >
              <Calendar className="w-5 h-5 text-sky-600 dark:text-sky-400" />
              <div className="text-xs font-semibold">Calendar</div>
              <div className="text-[11px] text-slate-500">Schedule &amp; Tasks</div>
            </button>
            <button
              onClick={() => onOpenTool('math')}
              className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[var(--office-accent)] text-left transition-colors flex flex-col gap-1.5"
            >
              <Calculator className="w-5 h-5 text-cyan-600 dark:text-cyan-400" />
              <div className="text-xs font-semibold">Ultimate Math</div>
              <div className="text-[11px] text-slate-500">Scientific &amp; Grapher</div>
            </button>
            <button
              onClick={() => onOpenTool('ocr')}
              className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[var(--office-accent)] text-left transition-colors flex flex-col gap-1.5"
            >
              <ScanText className="w-5 h-5 text-lime-600 dark:text-lime-400" />
              <div className="text-xs font-semibold">Offline OCR</div>
              <div className="text-[11px] text-slate-500">Scan Text Locally</div>
            </button>
          </div>
        </section>

        {/* Segmented Workspace Views */}
        <section className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-1 p-1 rounded-lg bg-slate-200/70 dark:bg-slate-900 border border-slate-200 dark:border-slate-800 overflow-x-auto">
              {(
                [
                  { id: 'all', label: 'All Documents' },
                  { id: 'recent', label: 'Recent' },
                  { id: 'pinned', label: 'Pinned' },
                  { id: 'favorites', label: 'Favorites' },
                  { id: 'templates', label: 'Templates Library' },
                  { id: 'explorer', label: 'File Explorer' },
                  { id: 'trash', label: `Recently Deleted (${trashedDocs.length})` },
                ] as { id: FilterView; label: string }[]
              ).map((t) => (
                <button
                  key={t.id}
                  onClick={() => setFilter(t.id)}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md whitespace-nowrap transition-colors ${
                    filter === t.id
                      ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                      : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                  }`}
                >
                  {t.label}
                </button>
              ))}
            </div>

            {filter === 'explorer' && (
              <div className="flex items-center gap-1.5 text-xs">
                <span className="text-slate-500">Folder:</span>
                <select
                  value={selectedFolder}
                  onChange={(e) => setSelectedFolder(e.target.value)}
                  className="px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
                >
                  {folders.map((f) => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
              </div>
            )}
          </div>

          {filter === 'templates' ? (
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              {TEMPLATES.map((tpl) => (
                <button
                  key={tpl.id}
                  onClick={() => onCreateDoc(tpl.kind, tpl.title, tpl.tplId)}
                  className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[var(--office-accent)] text-left space-y-2 transition-colors"
                >
                  <div className="flex items-center justify-between">
                    <KindIcon kind={tpl.kind} className="w-5 h-5" />
                    <span className="text-[11px] text-slate-400">{KIND_LABEL[tpl.kind]}</span>
                  </div>
                  <div className="text-sm font-semibold">{tpl.title}</div>
                  <div className="text-xs text-slate-500">{tpl.subtitle}</div>
                </button>
              ))}
            </div>
          ) : (
            <div className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
              <table className="w-full text-xs">
                <thead className="bg-slate-50 dark:bg-slate-800/70 text-slate-500 border-b border-slate-200 dark:border-slate-800">
                  <tr>
                    <th className="px-4 py-2.5 text-left font-semibold">Document</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Suite App</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Folder</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Modified</th>
                    <th className="px-4 py-2.5 text-right font-semibold">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                  {displayedDocs.map((d) => (
                    <tr key={d.id} className="hover:bg-slate-50 dark:hover:bg-slate-800/40">
                      <td className="px-4 py-2.5">
                        <button
                          onClick={() => !d.deletedAt && onOpenDoc(d.id)}
                          className="flex items-center gap-2.5 font-medium text-left hover:text-[var(--office-accent)]"
                        >
                          <KindIcon kind={d.kind} />
                          <span className="truncate max-w-xs">{d.title}</span>
                          {d.isEncrypted && <Lock className="w-3.5 h-3.5 text-amber-600 shrink-0" />}
                        </button>
                      </td>
                      <td className="px-4 py-2.5 text-slate-500">{KIND_LABEL[d.kind]}</td>
                      <td className="px-4 py-2.5 text-slate-500">
                        {!d.deletedAt ? (
                          <button
                            onClick={() => {
                              const next = prompt('Move to folder:', d.folder || 'My Documents');
                              if (next?.trim()) onMoveFolder(d.id, next.trim());
                            }}
                            className="hover:underline"
                          >
                            {d.folder || 'My Documents'}
                          </button>
                        ) : (
                          d.folder
                        )}
                      </td>
                      <td className="px-4 py-2.5 text-slate-500 tabular-nums">
                        {new Date(d.updatedAt).toLocaleString([], { dateStyle: 'medium', timeStyle: 'short' })}
                      </td>
                      <td className="px-4 py-2.5 text-right">
                        <div className="inline-flex items-center gap-1.5">
                          {!d.deletedAt ? (
                            <>
                              <button onClick={() => onTogglePin(d.id)} title="Pin" className={`p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${d.pinned ? 'text-[var(--office-accent)]' : 'text-slate-400'}`}>
                                <Pin className="w-3.5 h-3.5" />
                              </button>
                              <button onClick={() => onToggleFavorite(d.id)} title="Favorite" className={`p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 ${d.favorite ? 'text-amber-500' : 'text-slate-400'}`}>
                                <Star className="w-3.5 h-3.5" />
                              </button>
                              <button onClick={() => onToggleEncrypt(d)} title={d.isEncrypted ? 'Decrypt Document' : 'Encrypt with Password'} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-400 hover:text-slate-700">
                                {d.isEncrypted ? <Unlock className="w-3.5 h-3.5 text-amber-600" /> : <Lock className="w-3.5 h-3.5" />}
                              </button>
                              <button onClick={() => onMoveToTrash(d.id)} title="Move to Trash" className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-400 hover:text-rose-600">
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </>
                          ) : (
                            <>
                              <button onClick={() => onRestoreDoc(d.id)} className="px-2 py-1 rounded bg-slate-100 dark:bg-slate-800 text-emerald-600 inline-flex items-center gap-1">
                                <RotateCcw className="w-3 h-3" /> Restore
                              </button>
                              <button onClick={() => onPermanentDelete(d.id)} className="px-2 py-1 rounded bg-rose-50 dark:bg-rose-950/40 text-rose-600">
                                Delete Forever
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    </tr>
                  ))}
                  {displayedDocs.length === 0 && (
                    <tr>
                      <td colSpan={5} className="px-4 py-10 text-center text-slate-400">
                        {filter === 'trash'
                          ? 'Recently deleted folder is empty.'
                          : 'No documents match your filter. Create a new file above or open a local document.'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}
        </section>
      </div>
    </div>
  );
};
