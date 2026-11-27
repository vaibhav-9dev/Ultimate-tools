import React, { useRef, useState } from 'react';
import { CheckCircle2, Download, HelpCircle, Lock, ShieldCheck, Upload, X, XCircle } from 'lucide-react';
import type { SuiteSettings } from '../../types/office';
import { exportWorkspaceBackup, importWorkspaceBackup } from '../../storage/localDb';
import { QaTestResult, runAutomatedQaSuite } from '../../engines/qaSuite';

interface SettingsModalProps {
  initialTab?: 'settings' | 'help' | 'qa';
  settings: SuiteSettings;
  onUpdateSettings: (s: SuiteSettings) => void;
  onRefreshDocs: () => void;
  onClose: () => void;
}

const ACCENTS = [
  { name: 'Fluent Blue', color: '#0f6cbd' },
  { name: 'Emerald Ledger', color: '#0d9488' },
  { name: 'Indigo Slate', color: '#4f46e5' },
  { name: 'Crimson Studio', color: '#be123c' },
  { name: 'Amber Copper', color: '#b45309' },
  { name: 'Graphite', color: '#334155' },
];

export const SettingsModal: React.FC<SettingsModalProps> = ({
  initialTab = 'settings',
  settings,
  onUpdateSettings,
  onRefreshDocs,
  onClose,
}) => {
  const [tab, setTab] = useState<'settings' | 'help' | 'qa'>(initialTab);
  const [qaResults, setQaResults] = useState<QaTestResult[] | null>(null);
  const [backupMsg, setBackupMsg] = useState<string | null>(null);
  const restoreRef = useRef<HTMLInputElement>(null);

  const handleRunQa = async () => {
    const res = await runAutomatedQaSuite();
    setQaResults(res);
  };

  const handleRestore = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const count = await importWorkspaceBackup(file);
      onRefreshDocs();
      setBackupMsg(`Restored ${count} local documents from backup archive.`);
    } catch (err) {
      setBackupMsg(`Restore error: ${err instanceof Error ? err.message : String(err)}`);
    }
    e.target.value = '';
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
      <input ref={restoreRef} type="file" accept=".uobak,.json" className="hidden" onChange={handleRestore} />
      <div className="bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 rounded-xl border border-slate-200 dark:border-slate-800 shadow-2xl w-full max-w-3xl max-h-[85vh] flex flex-col overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200 dark:border-slate-800">
          <div className="flex items-center gap-2">
            {(['settings', 'help', 'qa'] as const).map((t) => (
              <button
                key={t}
                onClick={() => setTab(t)}
                className={`px-3 py-1.5 text-xs font-medium rounded-md capitalize ${
                  tab === t ? 'bg-[var(--office-accent)] text-white' : 'text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                }`}
              >
                {t === 'settings' ? 'Preferences & Security' : t === 'help' ? 'Offline Help Center' : 'Automated QA Suite'}
              </button>
            ))}
          </div>
          <button onClick={onClose} className="text-slate-400 hover:text-slate-700 dark:hover:text-slate-200">
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-6 space-y-6 text-xs">
          {tab === 'settings' && (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div className="space-y-1.5">
                  <span className="font-semibold text-slate-500">Appearance Mode</span>
                  <div className="flex gap-2">
                    <button
                      onClick={() => onUpdateSettings({ ...settings, theme: 'light' })}
                      className={`flex-1 py-2 rounded border ${settings.theme === 'light' ? 'border-[var(--office-accent)] bg-sky-50 text-[var(--office-accent)] font-semibold' : 'border-slate-200 dark:border-slate-700'}`}
                    >
                      Light Mode
                    </button>
                    <button
                      onClick={() => onUpdateSettings({ ...settings, theme: 'dark' })}
                      className={`flex-1 py-2 rounded border ${settings.theme === 'dark' ? 'border-[var(--office-accent)] bg-sky-950 text-sky-400 font-semibold' : 'border-slate-200 dark:border-slate-700'}`}
                    >
                      Dark Mode
                    </button>
                  </div>
                </div>

                <div className="space-y-1.5">
                  <span className="font-semibold text-slate-500">Interface Scaling</span>
                  <select
                    value={settings.uiScale}
                    onChange={(e) => onUpdateSettings({ ...settings, uiScale: Number(e.target.value) })}
                    className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    <option value={0.95}>Compact (95%)</option>
                    <option value={1}>Standard (100%)</option>
                    <option value={1.08}>Comfortable (108%)</option>
                  </select>
                </div>
              </div>

              <div className="space-y-2">
                <span className="font-semibold text-slate-500">Accent Color</span>
                <div className="flex flex-wrap gap-2">
                  {ACCENTS.map((a) => (
                    <button
                      key={a.color}
                      onClick={() => onUpdateSettings({ ...settings, accentColor: a.color })}
                      className={`px-3 py-1.5 rounded border flex items-center gap-2 ${
                        settings.accentColor === a.color ? 'border-slate-900 dark:border-white font-semibold' : 'border-slate-200 dark:border-slate-700'
                      }`}
                    >
                      <span className="w-3 h-3 rounded-full" style={{ backgroundColor: a.color }} />
                      {a.name}
                    </button>
                  ))}
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 pt-2 border-t border-slate-200 dark:border-slate-800">
                <label className="space-y-1">
                  <span className="font-semibold text-slate-500">Local Author Name</span>
                  <input
                    value={settings.userName}
                    onChange={(e) => onUpdateSettings({ ...settings, userName: e.target.value })}
                    className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                </label>

                <label className="flex items-center justify-between p-3 rounded border border-slate-200 dark:border-slate-800 cursor-pointer">
                  <div>
                    <div className="font-semibold">Optional Offline Assistant</div>
                    <div className="text-slate-400">Suite works fully even if disabled</div>
                  </div>
                  <input
                    type="checkbox"
                    checked={settings.offlineAiEnabled}
                    onChange={(e) => onUpdateSettings({ ...settings, offlineAiEnabled: e.target.checked })}
                  />
                </label>
              </div>

              <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 space-y-3">
                <div className="flex items-center gap-2 font-semibold">
                  <ShieldCheck className="w-4 h-4 text-emerald-600" />
                  <span>Local Backup &amp; Disaster Recovery</span>
                </div>
                <p className="text-slate-500">All documents, spreadsheets, presentations, notes, and calendar records reside locally in IndexedDB with zero telemetry or cloud sync.</p>
                <div className="flex flex-wrap gap-2">
                  <button
                    onClick={async () => {
                      await exportWorkspaceBackup();
                      onUpdateSettings({ ...settings, lastBackupAt: Date.now() });
                      setBackupMsg('Exported full .uobak workspace backup.');
                    }}
                    className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
                  >
                    <Download className="w-3.5 h-3.5" /> Export Workspace Backup (.uobak)
                  </button>
                  <button
                    onClick={() => restoreRef.current?.click()}
                    className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-200 dark:bg-slate-800 font-medium"
                  >
                    <Upload className="w-3.5 h-3.5" /> Restore from Backup
                  </button>
                </div>
                {backupMsg && <div className="text-emerald-600 dark:text-emerald-400">{backupMsg}</div>}
              </div>
            </>
          )}

          {tab === 'help' && (
            <div className="space-y-4 leading-relaxed">
              <div className="flex items-center gap-2 text-sm font-semibold">
                <HelpCircle className="w-4 h-4 text-[var(--office-accent)]" />
                <span>Ultimate Office — Offline Documentation</span>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="p-3.5 rounded border border-slate-200 dark:border-slate-800 space-y-1">
                  <div className="font-semibold">Keyboard Shortcuts</div>
                  <p className="text-slate-500">Ctrl+S: Save Snapshot · Ctrl+B/I/U: Rich Text Formatting · Arrow/Tab/Enter: Spreadsheet Cell Navigation · F5 / Slide Show: Present Deck · Esc: Exit Slide Show</p>
                </div>
                <div className="p-3.5 rounded border border-slate-200 dark:border-slate-800 space-y-1">
                  <div className="font-semibold">Supported Formats</div>
                  <p className="text-slate-500">Word: DOCX, ODT, RTF, TXT, PDF · Excel: XLSX, XLS, ODS, CSV, TSV, JSON, PDF · PowerPoint: PPTX, ODP, PDF, PNG · PDF Studio: Native PDF Merge, Split, Sign &amp; Annotate</p>
                </div>
                <div className="p-3.5 rounded border border-slate-200 dark:border-slate-800 space-y-1">
                  <div className="font-semibold flex items-center gap-1.5"><Lock className="w-3.5 h-3.5" /> AES-GCM Encryption</div>
                  <p className="text-slate-500">Lock any local document from the Dashboard file menu using PBKDF2-SHA256 + AES-256-GCM directly in your browser&apos;s WebCrypto module.</p>
                </div>
                <div className="p-3.5 rounded border border-slate-200 dark:border-slate-800 space-y-1">
                  <div className="font-semibold">Windows x64 Installer (.exe)</div>
                  <p className="text-slate-500">Export the project files and run <code>build-windows.bat</code> on Windows (or <code>npm run build:win</code> after installing Electron &amp; electron-builder) to generate both the NSIS Setup <code>.exe</code> installer (with Desktop/Start Menu shortcuts &amp; file associations) and a standalone Portable <code>.exe</code>.</p>
                </div>
              </div>
            </div>
          )}

          {tab === 'qa' && (
            <div className="space-y-4">
              <div className="flex items-center justify-between">
                <div>
                  <h4 className="text-sm font-semibold">Automated Engine Verification</h4>
                  <p className="text-slate-500">Runs live unit checks on the Formula Engine, PDF Engine, AES-GCM Encryption, and Offline Proofing.</p>
                </div>
                <button onClick={handleRunQa} className="px-4 py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Run All Tests
                </button>
              </div>
              {qaResults && (
                <div className="space-y-2">
                  {qaResults.map((r, i) => (
                    <div key={i} className="p-3 rounded border border-slate-200 dark:border-slate-800 flex items-center justify-between">
                      <div className="flex items-center gap-2.5">
                        {r.passed ? <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" /> : <XCircle className="w-4 h-4 text-rose-600 shrink-0" />}
                        <div>
                          <div className="font-semibold">{r.name}</div>
                          <div className="text-slate-500">{r.detail}</div>
                        </div>
                      </div>
                      <span className={`font-semibold ${r.passed ? 'text-emerald-600' : 'text-rose-600'}`}>
                        {r.passed ? 'PASS' : 'FAIL'}
                      </span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
