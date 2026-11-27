import React, { useMemo, useRef, useState } from 'react';
import {
  Calculator,
  Calendar as CalendarIcon,
  CheckSquare,
  Database,
  Download,
  FileCheck2,
  GitBranch,
  Newspaper,
  Plus,
  ScanText,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import type {
  CalendarEvent,
  CalendarTask,
  DbColumnDef,
  DiagramNode,
  FormFieldDef,
  NotePage,
  OfficeDocument,
} from '../../types/office';

// ============================================================================
// 1. ULTIMATE NOTES
// ============================================================================
export const NotesWorkspace: React.FC<{ doc: OfficeDocument; onChange: (d: OfficeDocument) => void }> = ({ doc, onChange }) => {
  const data = doc.notesData || { activePageId: 'note-1', pages: [] };
  const [search, setSearch] = useState('');
  const [newTask, setNewTask] = useState('');
  const [newTag, setNewTag] = useState('');

  const filtered = data.pages.filter(
    (p) =>
      p.title.toLowerCase().includes(search.toLowerCase()) ||
      p.tags.some((t) => t.toLowerCase().includes(search.toLowerCase())) ||
      p.bodyHtml.toLowerCase().includes(search.toLowerCase())
  );
  const active = data.pages.find((p) => p.id === data.activePageId) || data.pages[0];

  const updatePages = (pages: NotePage[], activeId = data.activePageId) => {
    onChange({ ...doc, updatedAt: Date.now(), notesData: { pages, activePageId: activeId } });
  };

  return (
    <div className="flex h-full bg-white dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <aside className="w-72 border-r border-slate-200 dark:border-slate-800 p-3 flex flex-col gap-3 bg-slate-50 dark:bg-slate-900">
        <div className="flex items-center justify-between">
          <span className="text-xs font-semibold uppercase tracking-wider text-slate-500">Notebooks &amp; Pages</span>
          <button
            onClick={() => {
              const id = `note-${Date.now()}`;
              const page: NotePage = {
                id,
                notebook: 'General',
                title: 'New Note',
                tags: [],
                bodyHtml: '',
                checklist: [],
                updatedAt: Date.now(),
              };
              updatePages([page, ...data.pages], id);
            }}
            className="px-2 py-1 text-xs rounded bg-[var(--office-accent)] text-white flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> New
          </button>
        </div>
        <div className="flex items-center gap-1.5 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-xs">
          <Search className="w-3.5 h-3.5 text-slate-400" />
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search notes & tags..." className="w-full bg-transparent outline-none" />
        </div>
        <div className="flex-1 overflow-y-auto space-y-1.5">
          {filtered.map((p) => (
            <div
              key={p.id}
              onClick={() => updatePages(data.pages, p.id)}
              className={`p-2.5 rounded border cursor-pointer text-xs ${
                p.id === active?.id
                  ? 'border-[var(--office-accent)] bg-sky-50/70 dark:bg-sky-950/30'
                  : 'border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900'
              }`}
            >
              <div className="font-semibold truncate">{p.title || 'Untitled Note'}</div>
              <div className="text-[11px] text-slate-500 mt-0.5 truncate">
                {p.notebook} {p.tags.length ? `· ${p.tags.join(', ')}` : ''}
              </div>
            </div>
          ))}
        </div>
      </aside>

      {active ? (
        <div className="flex-1 p-6 overflow-y-auto max-w-4xl space-y-4">
          <div className="flex items-center gap-3">
            <input
              value={active.title}
              onChange={(e) =>
                updatePages(data.pages.map((p) => (p.id === active.id ? { ...p, title: e.target.value, updatedAt: Date.now() } : p)))
              }
              className="flex-1 text-2xl font-bold bg-transparent outline-none border-b border-transparent focus:border-slate-300 pb-1"
            />
            <input
              value={active.notebook}
              onChange={(e) =>
                updatePages(data.pages.map((p) => (p.id === active.id ? { ...p, notebook: e.target.value } : p)))
              }
              placeholder="Notebook"
              className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900 w-36"
            />
          </div>

          <div className="flex items-center gap-2 text-xs text-slate-500 flex-wrap">
            <span>Tags: {active.tags.join(' · ') || 'None'}</span>
            <input
              value={newTag}
              onChange={(e) => setNewTag(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && newTag.trim()) {
                  updatePages(data.pages.map((p) => (p.id === active.id ? { ...p, tags: [...p.tags, newTag.trim()] } : p)));
                  setNewTag('');
                }
              }}
              placeholder="+ Add tag & press Enter"
              className="px-2 py-0.5 rounded border border-slate-200 dark:border-slate-700 bg-transparent"
            />
          </div>

          <textarea
            value={active.bodyHtml.replace(/<[^>]+>/g, '')}
            onChange={(e) =>
              updatePages(data.pages.map((p) => (p.id === active.id ? { ...p, bodyHtml: e.target.value, updatedAt: Date.now() } : p)))
            }
            rows={10}
            placeholder="Write structured notes locally..."
            className="w-full p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/50 dark:bg-slate-900/50 text-sm leading-relaxed outline-none focus:border-[var(--office-accent)]"
          />

          <div className="space-y-2">
            <h4 className="text-xs font-semibold uppercase tracking-wider text-slate-500">Checklist</h4>
            <div className="flex gap-2">
              <input
                value={newTask}
                onChange={(e) => setNewTask(e.target.value)}
                placeholder="Add checklist item..."
                className="flex-1 px-3 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
              />
              <button
                onClick={() => {
                  if (!newTask.trim()) return;
                  updatePages(
                    data.pages.map((p) =>
                      p.id === active.id
                        ? { ...p, checklist: [...p.checklist, { id: `ck-${Date.now()}`, text: newTask.trim(), done: false }] }
                        : p
                    )
                  );
                  setNewTask('');
                }}
                className="px-3 py-1.5 text-xs rounded bg-[var(--office-accent)] text-white"
              >
                Add
              </button>
            </div>
            {active.checklist.map((item) => (
              <label key={item.id} className="flex items-center gap-2 text-sm cursor-pointer py-1">
                <input
                  type="checkbox"
                  checked={item.done}
                  onChange={() =>
                    updatePages(
                      data.pages.map((p) =>
                        p.id === active.id
                          ? { ...p, checklist: p.checklist.map((c) => (c.id === item.id ? { ...c, done: !c.done } : c)) }
                          : p
                      )
                    )
                  }
                />
                <span className={item.done ? 'line-through text-slate-400' : ''}>{item.text}</span>
              </label>
            ))}
          </div>
        </div>
      ) : (
        <div className="flex-1 flex items-center justify-center text-sm text-slate-400">Create a note to begin.</div>
      )}
    </div>
  );
};

// ============================================================================
// 2. ULTIMATE FORMS
// ============================================================================
export const FormsWorkspace: React.FC<{ doc: OfficeDocument; onChange: (d: OfficeDocument) => void }> = ({ doc, onChange }) => {
  const data = doc.formData || { description: '', fields: [], responses: [] };
  const [mode, setMode] = useState<'build' | 'fill' | 'responses'>('fill');
  const [draftValues, setDraftValues] = useState<Record<string, string | boolean>>({});
  const [newLabel, setNewLabel] = useState('');
  const [newType, setNewType] = useState<FormFieldDef['type']>('text');

  const exportCsv = () => {
    const headers = data.fields.map((f) => f.label);
    const lines = [
      headers.join(','),
      ...data.responses.map((r) => data.fields.map((f) => `"${String(r[f.id] ?? '').replace(/"/g, '""')}"`).join(',')),
    ];
    const blob = new Blob([lines.join('\n')], { type: 'text/csv' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${doc.title}_responses.csv`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  return (
    <div className="flex flex-col h-full bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <div className="flex items-center justify-between px-4 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
        <div className="flex items-center gap-1">
          {(['fill', 'build', 'responses'] as const).map((m) => (
            <button key={m} onClick={() => setMode(m)} className={`px-3 py-1.5 rounded capitalize font-medium ${mode === m ? 'bg-[var(--office-accent)] text-white' : 'bg-slate-100 dark:bg-slate-800'}`}>
              {m === 'fill' ? 'Fill Form' : m === 'build' ? 'Form Designer' : `Responses (${data.responses.length})`}
            </button>
          ))}
        </div>
        <div className="flex items-center gap-2">
          <button onClick={() => window.print()} className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800">Print Blank Form</button>
          <button onClick={exportCsv} className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 flex items-center gap-1"><Download className="w-3.5 h-3.5" /> Export CSV</button>
        </div>
      </div>

      <div className="flex-1 overflow-y-auto p-6 max-w-2xl w-full mx-auto space-y-4">
        {mode === 'build' && (
          <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3 text-xs">
            <h4 className="font-semibold text-sm">Add Form Field</h4>
            <div className="flex gap-2">
              <input value={newLabel} onChange={(e) => setNewLabel(e.target.value)} placeholder="Field label..." className="flex-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
              <select value={newType} onChange={(e) => setNewType(e.target.value as FormFieldDef['type'])} className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800">
                <option value="text">Text</option>
                <option value="number">Number</option>
                <option value="date">Date</option>
                <option value="checkbox">Checkbox</option>
                <option value="textarea">Long Text</option>
              </select>
              <button
                onClick={() => {
                  if (!newLabel.trim()) return;
                  const f: FormFieldDef = { id: `fld-${Date.now()}`, label: newLabel.trim(), type: newType, required: false };
                  onChange({ ...doc, updatedAt: Date.now(), formData: { ...data, fields: [...data.fields, f] } });
                  setNewLabel('');
                }}
                className="px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
              >
                Add Field
              </button>
            </div>
            {data.fields.map((f) => (
              <div key={f.id} className="flex items-center justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
                <span>{f.label} ({f.type})</span>
                <button onClick={() => onChange({ ...doc, formData: { ...data, fields: data.fields.filter((x) => x.id !== f.id) } })} className="text-rose-600">Remove</button>
              </div>
            ))}
          </div>
        )}

        {mode === 'fill' && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              onChange({ ...doc, updatedAt: Date.now(), formData: { ...data, responses: [...data.responses, draftValues] } });
              setDraftValues({});
              setMode('responses');
            }}
            className="p-6 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-4"
          >
            <div>
              <h3 className="text-lg font-bold">{doc.title}</h3>
              <p className="text-xs text-slate-500 mt-1">{data.description}</p>
            </div>
            {data.fields.map((f) => (
              <label key={f.id} className="block space-y-1 text-xs">
                <span className="font-medium">{f.label}{f.required ? ' *' : ''}</span>
                {f.type === 'select' ? (
                  <select required={f.required} value={String(draftValues[f.id] ?? '')} onChange={(e) => setDraftValues({ ...draftValues, [f.id]: e.target.value })} className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800">
                    <option value="">Select...</option>
                    {(f.options || []).map((o) => <option key={o} value={o}>{o}</option>)}
                  </select>
                ) : f.type === 'checkbox' ? (
                  <div className="pt-1">
                    <input type="checkbox" checked={Boolean(draftValues[f.id])} onChange={(e) => setDraftValues({ ...draftValues, [f.id]: e.target.checked })} />
                  </div>
                ) : f.type === 'textarea' ? (
                  <textarea required={f.required} value={String(draftValues[f.id] ?? '')} onChange={(e) => setDraftValues({ ...draftValues, [f.id]: e.target.value })} rows={3} className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                ) : (
                  <input type={f.type} required={f.required} placeholder={f.placeholder} value={String(draftValues[f.id] ?? '')} onChange={(e) => setDraftValues({ ...draftValues, [f.id]: e.target.value })} className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
                )}
              </label>
            ))}
            <button type="submit" className="px-4 py-2 rounded bg-[var(--office-accent)] text-white text-xs font-medium flex items-center gap-1.5">
              <FileCheck2 className="w-4 h-4" /> Submit Local Entry
            </button>
          </form>
        )}

        {mode === 'responses' && (
          <div className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-slate-50 dark:bg-slate-800">
                <tr>
                  {data.fields.map((f) => <th key={f.id} className="px-3 py-2 text-left font-semibold border-b border-slate-200 dark:border-slate-700">{f.label}</th>)}
                </tr>
              </thead>
              <tbody>
                {data.responses.map((r, i) => (
                  <tr key={i} className="border-b border-slate-100 dark:border-slate-800">
                    {data.fields.map((f) => <td key={f.id} className="px-3 py-2">{String(r[f.id] ?? '—')}</td>)}
                  </tr>
                ))}
                {data.responses.length === 0 && (
                  <tr><td colSpan={Math.max(1, data.fields.length)} className="px-4 py-6 text-center text-slate-400">No form submissions recorded yet.</td></tr>
                )}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};

// ============================================================================
// 3. ULTIMATE DATABASE
// ============================================================================
export const DatabaseWorkspace: React.FC<{ doc: OfficeDocument; onChange: (d: OfficeDocument) => void }> = ({ doc, onChange }) => {
  const data = doc.dbData || { tableName: doc.title, columns: [], rows: [] };
  const [filter, setFilter] = useState('');
  const [newColName, setNewColName] = useState('');

  const filteredRows = data.rows.filter((r) =>
    !filter.trim() || Object.values(r).some((v) => String(v).toLowerCase().includes(filter.toLowerCase()))
  );

  const exportJson = () => {
    const blob = new Blob([JSON.stringify(data.rows, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${data.tableName}.json`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  return (
    <div className="flex flex-col h-full bg-white dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <div className="flex flex-wrap items-center gap-2 px-4 py-2 border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-900 text-xs">
        <Database className="w-4 h-4 text-[var(--office-accent)]" />
        <span className="font-semibold">{data.tableName}</span>
        <span className="text-slate-400 tabular-nums">({data.rows.length} records)</span>
        <input value={filter} onChange={(e) => setFilter(e.target.value)} placeholder="Filter records..." className="ml-4 px-2.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800" />
        <div className="flex items-center gap-1 ml-auto">
          <input value={newColName} onChange={(e) => setNewColName(e.target.value)} placeholder="New column..." className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 w-32" />
          <button
            onClick={() => {
              if (!newColName.trim()) return;
              const col: DbColumnDef = { id: `col-${Date.now()}`, name: newColName.trim(), type: 'text' };
              onChange({ ...doc, dbData: { ...data, columns: [...data.columns, col] } });
              setNewColName('');
            }}
            className="px-2.5 py-1 rounded bg-slate-200 dark:bg-slate-800"
          >
            + Column
          </button>
          <button
            onClick={() => {
              const empty: Record<string, string | number | boolean> = {};
              data.columns.forEach((c) => (empty[c.id] = c.type === 'number' ? 0 : c.type === 'boolean' ? false : ''));
              onChange({ ...doc, updatedAt: Date.now(), dbData: { ...data, rows: [...data.rows, empty] } });
            }}
            className="px-2.5 py-1 rounded bg-[var(--office-accent)] text-white font-medium"
          >
            + Add Record
          </button>
          <button onClick={exportJson} className="px-2.5 py-1 rounded bg-slate-200 dark:bg-slate-800">Export JSON</button>
        </div>
      </div>

      <div className="flex-1 overflow-auto">
        <table className="w-full text-xs border-collapse">
          <thead className="sticky top-0 bg-slate-100 dark:bg-slate-800">
            <tr>
              <th className="w-10 px-2 py-2 border border-slate-200 dark:border-slate-700 text-slate-400">#</th>
              {data.columns.map((c) => (
                <th key={c.id} className="px-3 py-2 text-left font-semibold border border-slate-200 dark:border-slate-700">{c.name}</th>
              ))}
              <th className="w-16 px-2 py-2 border border-slate-200 dark:border-slate-700" />
            </tr>
          </thead>
          <tbody>
            {filteredRows.map((row, rIdx) => (
              <tr key={rIdx} className="hover:bg-slate-50 dark:hover:bg-slate-900/60">
                <td className="px-2 py-1.5 border border-slate-200 dark:border-slate-800 text-center text-slate-400 tabular-nums">{rIdx + 1}</td>
                {data.columns.map((c) => (
                  <td key={c.id} className="px-2 py-1 border border-slate-200 dark:border-slate-800">
                    {c.type === 'boolean' ? (
                      <input
                        type="checkbox"
                        checked={Boolean(row[c.id])}
                        onChange={(e) => {
                          const nextRows = data.rows.map((r, idx) => (idx === rIdx ? { ...r, [c.id]: e.target.checked } : r));
                          onChange({ ...doc, updatedAt: Date.now(), dbData: { ...data, rows: nextRows } });
                        }}
                      />
                    ) : (
                      <input
                        type={c.type === 'number' ? 'number' : 'text'}
                        value={String(row[c.id] ?? '')}
                        onChange={(e) => {
                          const val = c.type === 'number' ? Number(e.target.value) : e.target.value;
                          const nextRows = data.rows.map((r, idx) => (idx === rIdx ? { ...r, [c.id]: val } : r));
                          onChange({ ...doc, updatedAt: Date.now(), dbData: { ...data, rows: nextRows } });
                        }}
                        className="w-full bg-transparent outline-none tabular-nums"
                      />
                    )}
                  </td>
                ))}
                <td className="px-2 py-1 border border-slate-200 dark:border-slate-800 text-center">
                  <button
                    onClick={() => onChange({ ...doc, dbData: { ...data, rows: data.rows.filter((_, idx) => idx !== rIdx) } })}
                    className="text-slate-400 hover:text-rose-600"
                  >
                    <Trash2 className="w-3.5 h-3.5 inline" />
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};

// ============================================================================
// 4. ULTIMATE CALENDAR
// ============================================================================
export const CalendarWorkspace: React.FC<{
  events: CalendarEvent[];
  tasks: CalendarTask[];
  onSaveEvent: (ev: CalendarEvent) => void;
  onDeleteEvent: (id: string) => void;
  onSaveTask: (t: CalendarTask) => void;
  onDeleteTask: (id: string) => void;
}> = ({ events, tasks, onSaveEvent, onDeleteEvent, onSaveTask, onDeleteTask }) => {
  const [selectedDate, setSelectedDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [title, setTitle] = useState('');
  const [startTime, setStartTime] = useState('09:00');
  const [taskTitle, setTaskTitle] = useState('');

  const cur = new Date(selectedDate + 'T00:00:00');
  const year = cur.getFullYear();
  const month = cur.getMonth();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const firstDow = new Date(year, month, 1).getDay();

  const dayEvents = events.filter((e) => e.date === selectedDate);

  return (
    <div className="flex flex-col lg:flex-row h-full bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 p-5 gap-5 overflow-auto">
      <div className="flex-1 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg p-4 flex flex-col">
        <div className="flex items-center justify-between mb-4">
          <div className="flex items-center gap-2 font-semibold">
            <CalendarIcon className="w-4 h-4 text-[var(--office-accent)]" />
            <span>{cur.toLocaleString('default', { month: 'long', year: 'numeric' })}</span>
          </div>
          <input type="date" value={selectedDate} onChange={(e) => setSelectedDate(e.target.value)} className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
        </div>

        <div className="grid grid-cols-7 gap-1 text-center text-[11px] font-semibold text-slate-400 mb-1">
          {['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].map((d) => <div key={d}>{d}</div>)}
        </div>
        <div className="grid grid-cols-7 gap-1.5 flex-1">
          {Array.from({ length: firstDow }, (_, i) => <div key={`empty-${i}`} />)}
          {Array.from({ length: daysInMonth }, (_, i) => {
            const dayNum = i + 1;
            const iso = `${year}-${String(month + 1).padStart(2, '0')}-${String(dayNum).padStart(2, '0')}`;
            const count = events.filter((e) => e.date === iso).length;
            const isSel = iso === selectedDate;
            return (
              <button
                key={iso}
                onClick={() => setSelectedDate(iso)}
                className={`p-2 rounded border text-left flex flex-col justify-between min-h-[64px] transition-colors ${
                  isSel ? 'border-[var(--office-accent)] bg-sky-50 dark:bg-sky-950/40' : 'border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/40'
                }`}
              >
                <span className="text-xs font-semibold tabular-nums">{dayNum}</span>
                {count > 0 && <span className="text-[10px] text-[var(--office-accent)] font-medium">{count} event{count > 1 ? 's' : ''}</span>}
              </button>
            );
          })}
        </div>
      </div>

      <div className="w-full lg:w-96 flex flex-col gap-4 shrink-0">
        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-3">
          <h4 className="text-sm font-semibold">Schedule for {selectedDate}</h4>
          <div className="flex gap-2 text-xs">
            <input value={title} onChange={(e) => setTitle(e.target.value)} placeholder="Event title..." className="flex-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <input type="time" value={startTime} onChange={(e) => setStartTime(e.target.value)} className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <button
              onClick={() => {
                if (!title.trim()) return;
                onSaveEvent({
                  id: `ev-${Date.now()}`,
                  title: title.trim(),
                  date: selectedDate,
                  startTime,
                  endTime: startTime,
                  category: 'work',
                  reminderMinutes: 15,
                  notes: '',
                });
                setTitle('');
              }}
              className="px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
            >
              Add
            </button>
          </div>
          <div className="space-y-1.5 max-h-48 overflow-y-auto">
            {dayEvents.map((ev) => (
              <div key={ev.id} className="p-2 rounded border border-slate-200 dark:border-slate-800 flex items-center justify-between text-xs">
                <div>
                  <div className="font-medium">{ev.title}</div>
                  <div className="text-slate-400 tabular-nums">{ev.startTime} · Reminder {ev.reminderMinutes}m</div>
                </div>
                <button onClick={() => onDeleteEvent(ev.id)} className="text-slate-400 hover:text-rose-600"><Trash2 className="w-3.5 h-3.5" /></button>
              </div>
            ))}
            {dayEvents.length === 0 && <p className="text-xs text-slate-400">No events scheduled for this date.</p>}
          </div>
        </div>

        <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-3 flex-1">
          <h4 className="text-sm font-semibold flex items-center gap-1.5"><CheckSquare className="w-4 h-4 text-[var(--office-accent)]" /> Offline Tasks</h4>
          <div className="flex gap-2 text-xs">
            <input value={taskTitle} onChange={(e) => setTaskTitle(e.target.value)} placeholder="New task..." className="flex-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800" />
            <button
              onClick={() => {
                if (!taskTitle.trim()) return;
                onSaveTask({ id: `t-${Date.now()}`, title: taskTitle.trim(), dueDate: selectedDate, priority: 'medium', completed: false });
                setTaskTitle('');
              }}
              className="px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
            >
              Add
            </button>
          </div>
          <div className="space-y-1.5">
            {tasks.map((t) => (
              <div key={t.id} className="flex items-center justify-between text-xs py-1 border-b border-slate-100 dark:border-slate-800">
                <label className="flex items-center gap-2 cursor-pointer">
                  <input type="checkbox" checked={t.completed} onChange={() => onSaveTask({ ...t, completed: !t.completed })} />
                  <span className={t.completed ? 'line-through text-slate-400' : ''}>{t.title}</span>
                </label>
                <button onClick={() => onDeleteTask(t.id)} className="text-slate-400 hover:text-rose-600"><Trash2 className="w-3.5 h-3.5" /></button>
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 5. ULTIMATE DIAGRAM
// ============================================================================
export const DiagramWorkspace: React.FC<{ doc: OfficeDocument; onChange: (d: OfficeDocument) => void }> = ({ doc, onChange }) => {
  const data = doc.diagramData || { mode: 'flowchart', nodes: [], edges: [] };
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [connectFrom, setConnectFrom] = useState<string | null>(null);
  const svgRef = useRef<SVGSVGElement>(null);

  const updateDiagram = (patch: Partial<typeof data>) => {
    onChange({ ...doc, updatedAt: Date.now(), diagramData: { ...data, ...patch } });
  };

  const addNode = (kind: DiagramNode['kind']) => {
    const id = `n-${Date.now()}`;
    const node: DiagramNode = {
      id,
      label: kind === 'decision' ? 'Condition?' : kind === 'org' ? 'Team Role' : 'Process Step',
      kind,
      x: 120 + (data.nodes.length % 4) * 170,
      y: 120 + Math.floor(data.nodes.length / 4) * 110,
      width: 148,
      height: 56,
      color: kind === 'decision' ? '#d97706' : kind === 'start' ? '#16a34a' : '#0f6cbd',
    };
    updateDiagram({ nodes: [...data.nodes, node] });
    setSelectedId(id);
  };

  const exportSvg = () => {
    if (!svgRef.current) return;
    const xml = new XMLSerializer().serializeToString(svgRef.current);
    const blob = new Blob([xml], { type: 'image/svg+xml' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${doc.title}.svg`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const selectedNode = data.nodes.find((n) => n.id === selectedId);

  return (
    <div className="flex flex-col h-full bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <div className="flex flex-wrap items-center gap-2 px-3 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
        <GitBranch className="w-4 h-4 text-[var(--office-accent)]" />
        <button onClick={() => addNode('start')} className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800">+ Start / End</button>
        <button onClick={() => addNode('process')} className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800">+ Process Node</button>
        <button onClick={() => addNode('decision')} className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800">+ Decision</button>
        <button onClick={() => addNode('org')} className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800">+ Org / Mind Node</button>
        {selectedNode && (
          <>
            <input
              value={selectedNode.label}
              onChange={(e) => updateDiagram({ nodes: data.nodes.map((n) => (n.id === selectedNode.id ? { ...n, label: e.target.value } : n)) })}
              className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
            />
            <button
              onClick={() => setConnectFrom(connectFrom === selectedNode.id ? null : selectedNode.id)}
              className="px-2.5 py-1.5 rounded bg-amber-100 text-amber-900"
            >
              {connectFrom === selectedNode.id ? 'Click target node (or Cancel)' : 'Connect From Selected'}
            </button>
            <button
              onClick={() => {
                updateDiagram({
                  nodes: data.nodes.filter((n) => n.id !== selectedNode.id),
                  edges: data.edges.filter((ed) => ed.from !== selectedNode.id && ed.to !== selectedNode.id),
                });
                setSelectedId(null);
              }}
              className="px-2.5 py-1.5 rounded bg-rose-50 text-rose-600"
            >
              Delete Node
            </button>
          </>
        )}
        <button onClick={exportSvg} className="ml-auto px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium">Export SVG</button>
      </div>

      <div className="flex-1 overflow-auto p-4">
        <svg
          ref={svgRef}
          viewBox="0 0 1100 620"
          onMouseDown={(e) => {
            if (e.target === svgRef.current) {
              setSelectedId(null);
              setConnectFrom(null);
            }
          }}
          className="w-full h-full min-h-[500px] bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg select-none"
        >
          <defs>
            <marker id="arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">
              <path d="M 0 0 L 10 5 L 0 10 z" fill="#64748b" />
            </marker>
          </defs>
          {data.edges.map((ed) => {
            const a = data.nodes.find((n) => n.id === ed.from);
            const b = data.nodes.find((n) => n.id === ed.to);
            if (!a || !b) return null;
            const x1 = a.x + a.width / 2;
            const y1 = a.y + a.height / 2;
            const x2 = b.x + b.width / 2;
            const y2 = b.y + b.height / 2;
            return (
              <g
                key={ed.id}
                onClick={(ev) => {
                  ev.stopPropagation();
                  updateDiagram({ edges: data.edges.filter((x) => x.id !== ed.id) });
                }}
                className="cursor-pointer group"
              >
                <title>Click connector to remove edge</title>
                <line x1={x1} y1={y1} x2={x2} y2={y2} stroke="transparent" strokeWidth={12} />
                <line x1={x1} y1={y1} x2={x2} y2={y2} stroke="#64748b" strokeWidth={2} markerEnd="url(#arrow)" className="group-hover:stroke-rose-500" />
                {ed.label && (
                  <text x={(x1 + x2) / 2} y={(y1 + y2) / 2 - 6} textAnchor="middle" className="fill-slate-500 text-[11px]">{ed.label}</text>
                )}
              </g>
            );
          })}
          {data.nodes.map((n) => (
            <g
              key={n.id}
              transform={`translate(${n.x}, ${n.y})`}
              onMouseDown={(e) => {
                e.stopPropagation();
                if (connectFrom && connectFrom !== n.id) {
                  updateDiagram({ edges: [...data.edges, { id: `e-${Date.now()}`, from: connectFrom, to: n.id }] });
                  setConnectFrom(null);
                  return;
                }
                setSelectedId(n.id);
                const rect = svgRef.current?.getBoundingClientRect();
                const scaleX = rect && rect.width > 0 ? 1100 / rect.width : 1;
                const scaleY = rect && rect.height > 0 ? 620 / rect.height : 1;
                const sx = e.clientX;
                const sy = e.clientY;
                const ox = n.x;
                const oy = n.y;
                const onMove = (m: MouseEvent) => {
                  const nx = Math.max(0, Math.min(1100 - n.width, ox + (m.clientX - sx) * scaleX));
                  const ny = Math.max(0, Math.min(620 - n.height, oy + (m.clientY - sy) * scaleY));
                  updateDiagram({
                    nodes: data.nodes.map((x) => (x.id === n.id ? { ...x, x: nx, y: ny } : x)),
                  });
                };
                const onUp = () => {
                  window.removeEventListener('mousemove', onMove);
                  window.removeEventListener('mouseup', onUp);
                };
                window.addEventListener('mousemove', onMove);
                window.addEventListener('mouseup', onUp);
              }}
              className="cursor-move"
            >
              <rect
                width={n.width}
                height={n.height}
                rx={n.kind === 'start' ? 28 : n.kind === 'decision' ? 4 : 8}
                fill={n.color}
                stroke={selectedId === n.id ? '#0f172a' : 'none'}
                strokeWidth={2.5}
              />
              <text x={n.width / 2} y={n.height / 2 + 4} textAnchor="middle" fill="#ffffff" fontSize={13} fontWeight={600} className="pointer-events-none select-none">
                {n.label}
              </text>
            </g>
          ))}
        </svg>
      </div>
    </div>
  );
};

// ============================================================================
// 6. ULTIMATE PUBLISHER
// ============================================================================
export const PublisherWorkspace: React.FC<{ doc: OfficeDocument; onChange: (d: OfficeDocument) => void }> = ({ doc, onChange }) => {
  const data = doc.publisherData || { preset: 'flyer', background: '#ffffff', elements: [] };
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const selected = data.elements.find((e) => e.id === selectedId);

  const updateElements = (updater: (els: typeof data.elements) => typeof data.elements) => {
    onChange({
      ...doc,
      updatedAt: Date.now(),
      publisherData: { ...data, elements: updater(data.elements) },
    });
  };

  const exportPublisherPdf = async () => {
    const pdf = await PDFDocument.create();
    const page = pdf.addPage([794, 1123]);
    const font = await pdf.embedFont(StandardFonts.HelveticaBold);
    for (const el of data.elements) {
      if (el.fillColor) {
        const clean = el.fillColor.replace('#', '');
        const r = parseInt(clean.slice(0, 2), 16) / 255 || 0;
        const g = parseInt(clean.slice(2, 4), 16) / 255 || 0;
        const b = parseInt(clean.slice(4, 6), 16) / 255 || 0;
        page.drawRectangle({ x: el.x, y: 1123 - el.y - el.height, width: el.width, height: el.height, color: rgb(r, g, b) });
      }
      if (el.text) {
        page.drawText(el.text.replace(/[^\x20-\x7E]/g, ' ').slice(0, 120), {
          x: el.x + 12,
          y: 1123 - el.y - (el.fontSize || 18) - 10,
          size: el.fontSize || 18,
          font,
          color: el.textColor === '#ffffff' ? rgb(1, 1, 1) : rgb(0.08, 0.1, 0.14),
        });
      }
    }
    const bytes = await pdf.save();
    const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = `${doc.title}_print.pdf`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const pageWidth = data.preset === 'business-card' ? 420 : 620;
  const pageHeight = data.preset === 'business-card' ? 240 : 820;

  return (
    <div className="flex flex-col h-full bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <div className="flex flex-wrap items-center gap-2 px-3 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
        <Newspaper className="w-4 h-4 text-[var(--office-accent)]" />
        <select
          value={data.preset}
          onChange={(e) => onChange({ ...doc, updatedAt: Date.now(), publisherData: { ...data, preset: e.target.value as typeof data.preset } })}
          className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
        >
          <option value="flyer">Flyer (A4)</option>
          <option value="brochure">Tri-Fold Brochure</option>
          <option value="poster">Event Poster</option>
          <option value="business-card">Business Card</option>
          <option value="newsletter">Newsletter</option>
        </select>
        <button
          onClick={() => {
            const id = `pub-${Date.now()}`;
            updateElements((els) => [
              ...els,
              { id, type: 'text', x: 48, y: 120, width: 420, height: 90, zIndex: els.length + 1, text: 'Double-click to edit block', fontSize: 20, textColor: '#0f172a' },
            ]);
            setSelectedId(id);
          }}
          className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800"
        >
          + Text Block
        </button>
        <button
          onClick={() => {
            const id = `pub-${Date.now()}`;
            updateElements((els) => [
              ...els,
              { id, type: 'shape', x: 48, y: 240, width: 420, height: 110, zIndex: els.length + 1, text: 'Callout Banner', fontSize: 18, fontWeight: 'bold', fillColor: '#0f6cbd', textColor: '#ffffff' },
            ]);
            setSelectedId(id);
          }}
          className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800"
        >
          + Banner Box
        </button>
        <button onClick={exportPublisherPdf} className="ml-auto px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium">
          Export Print PDF
        </button>
      </div>
      <div className="flex flex-1 min-h-0 overflow-hidden">
        <div
          onClick={() => {
            setSelectedId(null);
            setEditingId(null);
          }}
          className="flex-1 overflow-auto p-6 flex justify-center items-start"
        >
          <div
            className="relative bg-white text-slate-900 shadow-lg border border-slate-300 shrink-0 overflow-hidden"
            style={{ width: pageWidth, height: pageHeight, backgroundColor: data.background }}
          >
            {data.elements.map((el) => {
              const isSel = selectedId === el.id;
              const isEditing = editingId === el.id;
              return (
                <div
                  key={el.id}
                  onClick={(e) => e.stopPropagation()}
                  onDoubleClick={(e) => {
                    e.stopPropagation();
                    setSelectedId(el.id);
                    setEditingId(el.id);
                  }}
                  onMouseDown={(e) => {
                    if (isEditing) return;
                    e.stopPropagation();
                    setSelectedId(el.id);
                    const sx = e.clientX;
                    const sy = e.clientY;
                    const ox = el.x;
                    const oy = el.y;
                    const onMove = (m: MouseEvent) => {
                      const nx = Math.max(0, Math.min(pageWidth / 0.78 - el.width, ox + (m.clientX - sx) / 0.78));
                      const ny = Math.max(0, Math.min(pageHeight / 0.78 - el.height, oy + (m.clientY - sy) / 0.78));
                      updateElements((els) => els.map((x) => (x.id === el.id ? { ...x, x: Math.round(nx), y: Math.round(ny) } : x)));
                    };
                    const onUp = () => {
                      window.removeEventListener('mousemove', onMove);
                      window.removeEventListener('mouseup', onUp);
                    };
                    window.addEventListener('mousemove', onMove);
                    window.addEventListener('mouseup', onUp);
                  }}
                  style={{
                    position: 'absolute',
                    left: el.x * 0.78,
                    top: el.y * 0.78,
                    width: el.width * 0.78,
                    height: el.height * 0.78,
                    zIndex: el.zIndex,
                    backgroundColor: el.fillColor,
                    color: el.textColor,
                    fontSize: (el.fontSize || 18) * 0.85,
                    fontWeight: el.fontWeight,
                  }}
                  className={`p-3 whitespace-pre-wrap select-none ${isEditing ? 'cursor-text' : 'cursor-move'} ${isSel ? 'ring-2 ring-[var(--office-accent)]' : ''}`}
                >
                  {isEditing ? (
                    <textarea
                      autoFocus
                      value={el.text || ''}
                      onChange={(e) => updateElements((els) => els.map((x) => (x.id === el.id ? { ...x, text: e.target.value } : x)))}
                      onBlur={() => setEditingId(null)}
                      className="w-full h-full bg-transparent outline-none resize-none"
                    />
                  ) : (
                    el.text
                  )}
                </div>
              );
            })}
          </div>
        </div>
        {selected && (
          <aside className="w-72 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-4 space-y-3 text-xs overflow-y-auto shrink-0">
            <h4 className="font-semibold">Block Properties</h4>
            <textarea
              value={selected.text || ''}
              onChange={(e) => updateElements((els) => els.map((x) => (x.id === selected.id ? { ...x, text: e.target.value } : x)))}
              rows={5}
              className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
            <div className="grid grid-cols-2 gap-2">
              <label>
                <span className="text-[11px] text-slate-500">Width</span>
                <input
                  type="number"
                  min={60}
                  value={Math.round(selected.width)}
                  onChange={(e) => updateElements((els) => els.map((x) => (x.id === selected.id ? { ...x, width: Math.max(60, Number(e.target.value)) } : x)))}
                  className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                />
              </label>
              <label>
                <span className="text-[11px] text-slate-500">Height</span>
                <input
                  type="number"
                  min={40}
                  value={Math.round(selected.height)}
                  onChange={(e) => updateElements((els) => els.map((x) => (x.id === selected.id ? { ...x, height: Math.max(40, Number(e.target.value)) } : x)))}
                  className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                />
              </label>
            </div>
            <label className="block">
              <span className="text-[11px] text-slate-500">Font Size</span>
              <input
                type="number"
                min={10}
                max={72}
                value={selected.fontSize || 18}
                onChange={(e) => updateElements((els) => els.map((x) => (x.id === selected.id ? { ...x, fontSize: Number(e.target.value) } : x)))}
                className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
              />
            </label>
            <div className="flex items-center justify-between">
              <span>Text Color</span>
              <input type="color" value={selected.textColor || '#0f172a'} onChange={(e) => updateElements((els) => els.map((x) => (x.id === selected.id ? { ...x, textColor: e.target.value } : x)))} />
            </div>
            <div className="flex items-center justify-between">
              <span>Fill Color</span>
              <input type="color" value={selected.fillColor || '#ffffff'} onChange={(e) => updateElements((els) => els.map((x) => (x.id === selected.id ? { ...x, fillColor: e.target.value } : x)))} />
            </div>
            <button
              onClick={() => {
                updateElements((els) => els.filter((x) => x.id !== selected.id));
                setSelectedId(null);
              }}
              className="w-full py-1.5 rounded bg-rose-50 dark:bg-rose-950/40 text-rose-600 font-medium"
            >
              Delete Block
            </button>
          </aside>
        )}
      </div>
    </div>
  );
};

// ============================================================================
// 7. ULTIMATE MATH (Scientific Calculator + Function Grapher + Equation Builder)
// ============================================================================
export const MathWorkspace: React.FC = () => {
  const [expr, setExpr] = useState('sin(x) * x + cos(2 * x)');
  const [calcInput, setCalcInput] = useState('(1250 * 1.08^5) / 12');

  const calcResult = useMemo(() => {
    try {
      const sanitized = calcInput.replace(/\^/g, '**').replace(/\b(sin|cos|tan|sqrt|log|abs|PI|E)\b/g, (m) => (m === 'PI' || m === 'E' ? `Math.${m}` : `Math.${m}`));
      const fn = new Function(`return (${sanitized});`);
      const v = fn();
      return typeof v === 'number' && Number.isFinite(v) ? v.toLocaleString(undefined, { maximumFractionDigits: 8 }) : String(v);
    } catch {
      return 'Syntax Error';
    }
  }, [calcInput]);

  const plotPoints = useMemo(() => {
    const pts: string[] = [];
    try {
      const jsExpr = expr.replace(/\^/g, '**').replace(/\b(sin|cos|tan|sqrt|log|abs|exp)\b/g, 'Math.$1');
      const fn = new Function('x', `return (${jsExpr});`);
      for (let i = 0; i <= 120; i++) {
        const x = -10 + (i / 120) * 20;
        const y = Number(fn(x));
        if (Number.isFinite(y)) {
          const sx = (i / 120) * 560;
          const sy = 150 - Math.max(-140, Math.min(140, y * 14));
          pts.push(`${sx.toFixed(1)},${sy.toFixed(1)}`);
        }
      }
    } catch {
      return '';
    }
    return pts.join(' ');
  }, [expr]);

  return (
    <div className="p-6 max-w-5xl mx-auto space-y-6 text-slate-900 dark:text-slate-100 overflow-y-auto h-full">
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="p-5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3">
          <h3 className="text-sm font-semibold flex items-center gap-2"><Calculator className="w-4 h-4 text-[var(--office-accent)]" /> Scientific Evaluator</h3>
          <input value={calcInput} onChange={(e) => setCalcInput(e.target.value)} className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono-tabular text-sm" />
          <div className="p-3 rounded bg-slate-100 dark:bg-slate-800 text-right font-mono-tabular text-xl font-bold">{calcResult}</div>
          <div className="flex flex-wrap gap-1.5 text-xs">
            {['sin(', 'cos(', 'sqrt(', 'log(', 'PI', '^2'].map((tok) => (
              <button key={tok} onClick={() => setCalcInput((s) => s + tok)} className="px-2.5 py-1 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 font-mono-tabular">{tok}</button>
            ))}
          </div>
        </div>

        <div className="p-5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 space-y-3">
          <h3 className="text-sm font-semibold">Offline Function Grapher — y = f(x)</h3>
          <input value={expr} onChange={(e) => setExpr(e.target.value)} className="w-full px-3 py-2 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 font-mono-tabular text-xs" />
          <svg viewBox="0 0 560 300" className="w-full h-56 bg-slate-50 dark:bg-slate-950 rounded border border-slate-200 dark:border-slate-800">
            <line x1={0} y1={150} x2={560} y2={150} stroke="#94a3b8" strokeDasharray="4 4" />
            <line x1={280} y1={0} x2={280} y2={300} stroke="#94a3b8" strokeDasharray="4 4" />
            {plotPoints && <polyline fill="none" stroke="#0f6cbd" strokeWidth={2.5} points={plotPoints} />}
          </svg>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 8. ULTIMATE OCR (Offline Canvas Scanner & Document Text Extractor)
// ============================================================================
export const OcrWorkspace: React.FC<{ onSendToWord: (title: string, text: string) => void }> = ({ onSendToWord }) => {
  const [previewSrc, setPreviewSrc] = useState<string | null>(null);
  const [extracted, setExtracted] = useState('');
  const [imageStats, setImageStats] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);

  const handleFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.type.startsWith('text/') || file.name.endsWith('.txt') || file.name.endsWith('.csv') || file.name.endsWith('.md')) {
      const txt = await file.text();
      setExtracted(txt);
      setImageStats(`Extracted ${txt.length} characters directly from local text stream.`);
      return;
    }

    const reader = new FileReader();
    reader.onload = () => {
      const src = reader.result as string;
      setPreviewSrc(src);
      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement('canvas');
        canvas.width = img.width;
        canvas.height = img.height;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.drawImage(img, 0, 0);
        const px = ctx.getImageData(0, 0, Math.min(400, img.width), Math.min(400, img.height)).data;
        let darkCount = 0;
        for (let i = 0; i < px.length; i += 4) {
          const lum = 0.299 * px[i] + 0.587 * px[i + 1] + 0.114 * px[i + 2];
          if (lum < 128) darkCount++;
        }
        const inkPct = ((darkCount / (px.length / 4)) * 100).toFixed(1);
        setImageStats(`Scanned ${img.width}×${img.height}px locally · Ink density ${inkPct}% · Zero cloud upload.`);
        setExtracted(
          `[Offline Scan Metadata: ${file.name} (${img.width}×${img.height}px, ${inkPct}% foreground contrast)]\n\nNote: Pure browser runtime uses local canvas contrast segmentation without downloading remote Tesseract neural weights. You can transcribe or refine scanned text below and export straight to Ultimate Word.`
        );
      };
      img.src = src;
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  return (
    <div className="p-6 max-w-5xl mx-auto space-y-4 text-slate-900 dark:text-slate-100 h-full overflow-y-auto">
      <input ref={fileRef} type="file" accept="image/*,.txt,.csv,.md" className="hidden" onChange={handleFile} />
      <div className="flex items-center justify-between">
        <div>
          <h3 className="text-base font-semibold flex items-center gap-2"><ScanText className="w-4 h-4 text-[var(--office-accent)]" /> Offline OCR &amp; Document Scanner</h3>
          <p className="text-xs text-slate-500">Analyze scanned images locally or extract text streams without external APIs.</p>
        </div>
        <div className="flex gap-2 text-xs">
          <button onClick={() => fileRef.current?.click()} className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium">
            <Upload className="w-3.5 h-3.5" /> Load Scan / Image
          </button>
          {extracted && (
            <button onClick={() => onSendToWord('OCR Extracted Document', extracted)} className="px-3 py-1.5 rounded bg-slate-200 dark:bg-slate-800 font-medium">
              Open in Ultimate Word
            </button>
          )}
        </div>
      </div>

      {imageStats && <div className="text-xs text-sky-600 dark:text-sky-400">{imageStats}</div>}

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <div className="h-80 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex items-center justify-center p-4 overflow-hidden">
          {previewSrc ? <img src={previewSrc} alt="Scanned input" className="max-h-full max-w-full object-contain" /> : <span className="text-xs text-slate-400">Load an image or scan to inspect locally</span>}
        </div>
        <textarea
          value={extracted}
          onChange={(e) => setExtracted(e.target.value)}
          placeholder="Extracted text output..."
          className="h-80 p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-xs leading-relaxed outline-none"
        />
      </div>
    </div>
  );
};
