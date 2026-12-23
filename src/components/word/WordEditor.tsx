import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  BookOpen,
  Check,
  Columns,
  Download,
  FileText,
  Highlighter,
  History,
  Image as ImageIcon,
  Indent,
  Italic,
  Link2,
  List,
  ListOrdered,
  Lock,
  MessageSquare,
  Outdent,
  Printer,
  Redo2,
  Replace,
  Save,
  Search,
  Sparkles,
  Strikethrough,
  Table as TableIcon,
  Underline,
  Undo2,
  Unlock,
  Upload,
} from 'lucide-react';
import type { DocumentComment, OfficeDocument, PageSizeKey, WordDocData } from '../../types/office';
import {
  exportWordDocx,
  exportWordOdt,
  exportWordPdf,
  exportWordRtf,
  exportWordTxt,
  importWordFile,
} from '../../engines/officeInterop';
import { runOfflineSpellAndGrammarCheck } from '../../engines/offlineAiEngine';
import { convertPdfToWordHtml, uint8ToBase64 } from '../../engines/pdfEngine';

interface WordEditorProps {
  doc: OfficeDocument;
  onChange: (updated: OfficeDocument) => void;
  onSaveSnapshot: (label?: string) => void;
  userName: string;
}

type RibbonTab = 'File' | 'Home' | 'Insert' | 'Layout' | 'Design' | 'Review' | 'View';

const PAGE_DIMENSIONS_MM: Record<PageSizeKey, { w: number; h: number }> = {
  A4: { w: 210, h: 297 },
  Letter: { w: 215.9, h: 279.4 },
  Legal: { w: 215.9, h: 355.6 },
  Custom: { w: 210, h: 297 },
};

const SYMBOLS = ['±', '×', '÷', '≈', '≠', '≤', '≥', '∞', '∑', '∏', '√', 'π', 'Δ', 'θ', 'λ', 'Ω', '→', '⇒', '©', '®', '™', '§', '°', '€', '£', '¥'];

export const WordEditor: React.FC<WordEditorProps> = ({ doc, onChange, onSaveSnapshot, userName }) => {
  const data: WordDocData = doc.wordData || {
    html: '<p></p>',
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
    mailMergeHeaders: ['FirstName', 'Company'],
    mailMergeRows: [],
  };

  const [tab, setTab] = useState<RibbonTab>('Home');
  const [sidePanel, setSidePanel] = useState<'none' | 'nav' | 'comments' | 'history' | 'grammar' | 'mailmerge'>('nav');
  const [findOpen, setFindOpen] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [showRuler, setShowRuler] = useState(true);
  const [printPreview, setPrintPreview] = useState(false);
  const [newComment, setNewComment] = useState('');
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [fontFamily, setFontFamily] = useState('Segoe UI');
  const [fontSize, setFontSize] = useState('3');

  const editorRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const pdfInputRef = useRef<HTMLInputElement>(null);
  const imgInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (editorRef.current && document.activeElement !== editorRef.current && editorRef.current.innerHTML !== data.html) {
      editorRef.current.innerHTML = data.html;
    }
  }, [doc.id, data.html]);

  const updateWord = (patch: Partial<WordDocData>, trackNote?: string) => {
    const nextWord = { ...data, ...patch };
    if (trackNote && data.trackChanges) {
      nextWord.trackedChanges = [
        {
          id: `tc-${Date.now()}`,
          type: 'format',
          author: userName,
          timestamp: Date.now(),
          snippet: trackNote,
        },
        ...nextWord.trackedChanges,
      ];
    }
    onChange({
      ...doc,
      updatedAt: Date.now(),
      wordData: nextWord,
    });
  };

  const syncHtmlFromDom = (snippet?: string) => {
    if (!editorRef.current) return;
    const html = editorRef.current.innerHTML;
    const nextWord: WordDocData = { ...data, html };
    if (data.trackChanges && snippet) {
      nextWord.trackedChanges = [
        {
          id: `tc-${Date.now()}`,
          type: 'insert',
          author: userName,
          timestamp: Date.now(),
          snippet,
        },
        ...nextWord.trackedChanges.slice(0, 49),
      ];
    }
    onChange({ ...doc, updatedAt: Date.now(), wordData: nextWord });
  };

  const exec = (cmd: string, value?: string) => {
    if (data.protectedReadOnly) return;
    editorRef.current?.focus();
    document.execCommand(cmd, false, value);
    syncHtmlFromDom(`Applied ${cmd}`);
  };

  const plainText = useMemo(() => {
    const div = document.createElement('div');
    div.innerHTML = data.html || '';
    return div.innerText || div.textContent || '';
  }, [data.html]);

  const stats = useMemo(() => runOfflineSpellAndGrammarCheck(plainText), [plainText]);

  const headings = useMemo(() => {
    const div = document.createElement('div');
    div.innerHTML = data.html || '';
    return Array.from(div.querySelectorAll('h1, h2, h3')).map((h, i) => ({
      id: i,
      level: h.tagName.toLowerCase(),
      text: (h.textContent || '').trim() || `Heading ${i + 1}`,
    }));
  }, [data.html]);

  const pageCount = useMemo(() => {
    const matches = (data.html || '').match(/data-word-page-break|— Page Break —/g);
    if (matches && matches.length > 0) return matches.length + 1;
    const estByWords = Math.max(1, Math.ceil(stats.wordCount / 380));
    return estByWords;
  }, [data.html, stats.wordCount]);

  const pageDims = useMemo(() => {
    const base =
      data.pageSize === 'Custom'
        ? { w: data.customWidthMm || 210, h: data.customHeightMm || 297 }
        : PAGE_DIMENSIONS_MM[data.pageSize];
    const wMm = data.orientation === 'landscape' ? base.h : base.w;
    const hMm = data.orientation === 'landscape' ? base.w : base.h;
    return { wPx: Math.round(wMm * 3.7795), hPx: Math.round(hMm * 3.7795) };
  }, [data.pageSize, data.customWidthMm, data.customHeightMm, data.orientation]);

  const insertHtmlAtCursor = (snippet: string) => {
    if (data.protectedReadOnly) return;
    editorRef.current?.focus();
    document.execCommand('insertHTML', false, snippet);
    syncHtmlFromDom('Inserted object');
  };

  const handleInsertTable = () => {
    const html = `<table style="width:100%;border-collapse:collapse;margin:12px 0;">
      <tr><th style="border:1px solid #94a3b8;padding:8px;background:#f1f5f9;text-align:left;">Header 1</th><th style="border:1px solid #94a3b8;padding:8px;background:#f1f5f9;text-align:left;">Header 2</th><th style="border:1px solid #94a3b8;padding:8px;background:#f1f5f9;text-align:left;">Header 3</th></tr>
      <tr><td style="border:1px solid #cbd5e1;padding:8px;">Cell A1</td><td style="border:1px solid #cbd5e1;padding:8px;">Cell B1</td><td style="border:1px solid #cbd5e1;padding:8px;">Cell C1</td></tr>
      <tr><td style="border:1px solid #cbd5e1;padding:8px;">Cell A2</td><td style="border:1px solid #cbd5e1;padding:8px;">Cell B2</td><td style="border:1px solid #cbd5e1;padding:8px;">Cell C2</td></tr>
    </table><p></p>`;
    insertHtmlAtCursor(html);
  };

  const handleGenerateToc = () => {
    if (!headings.length) {
      setStatusMsg('Add Heading 1–3 styles to generate a Table of Contents.');
      return;
    }
    const tocHtml = `<div style="border:1px solid #cbd5e1;background:#f8fafc;padding:12px 16px;margin:12px 0;border-radius:4px;">
      <div style="font-weight:700;margin-bottom:6px;color:#0f172a;">Table of Contents</div>
      ${headings
        .map(
          (h, idx) =>
            `<div style="margin-left:${h.level === 'h2' ? 16 : h.level === 'h3' ? 32 : 0}px;font-size:13px;padding:2px 0;">${idx + 1}. ${h.text}</div>`
        )
        .join('')}
    </div>`;
    const nextHtml = tocHtml + (editorRef.current?.innerHTML || data.html);
    if (editorRef.current) editorRef.current.innerHTML = nextHtml;
    updateWord({ html: nextHtml });
    setStatusMsg('Table of Contents inserted.');
  };

  const handleReplaceAll = () => {
    if (!findText) return;
    const current = editorRef.current?.innerHTML || data.html;
    const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const nextHtml = current.replace(new RegExp(escaped, 'gi'), replaceText);
    if (editorRef.current) editorRef.current.innerHTML = nextHtml;
    updateWord({ html: nextHtml });
    setStatusMsg(`Replaced occurrences of "${findText}".`);
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const ext = file.name.split('.').pop()?.toLowerCase() || '';
      if (ext === 'pdf') {
        setStatusMsg(`Reflowing ${file.name} into editable Word text...`);
        const bytes = new Uint8Array(await file.arrayBuffer());
        const b64 = uint8ToBase64(bytes);
        const res = await convertPdfToWordHtml(b64, { includePageBreaks: true });
        if (editorRef.current) editorRef.current.innerHTML = res.html;
        onChange({
          ...doc,
          title: file.name.replace(/\.pdf$/i, '') || doc.title,
          updatedAt: Date.now(),
          wordData: { ...data, ...res.wordData },
        });
        setStatusMsg(
          `Converted PDF (${res.pageCount} page${res.pageCount === 1 ? '' : 's'}) into editable Word text. Export as DOCX or PDF when ready.`
        );
      } else {
        const res = await importWordFile(file);
        if (editorRef.current && res.data.html) editorRef.current.innerHTML = res.data.html;
        onChange({
          ...doc,
          title: res.title || doc.title,
          updatedAt: Date.now(),
          wordData: { ...data, ...res.data },
        });
        setStatusMsg(res.warnings[0] || `Imported ${file.name}`);
      }
    } catch (err) {
      setStatusMsg(`Import failed: ${err instanceof Error ? err.message : String(err)}`);
    }
    e.target.value = '';
  };

  const handleInsertImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        insertHtmlAtCursor(`<img src="${reader.result}" alt="${file.name}" style="max-width:100%;height:auto;border-radius:4px;margin:8px 0;" />`);
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const addComment = () => {
    if (!newComment.trim()) return;
    const comment: DocumentComment = {
      id: `cmt-${Date.now()}`,
      author: userName,
      text: newComment.trim(),
      createdAt: Date.now(),
      resolved: false,
    };
    onChange({ ...doc, comments: [comment, ...doc.comments], updatedAt: Date.now() });
    setNewComment('');
  };

  const applyGrammarFix = (match: string, suggestion: string) => {
    const cur = editorRef.current?.innerHTML || data.html;
    const escaped = match.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const nextHtml = cur.replace(new RegExp(`\\b${escaped}\\b`, 'gi'), suggestion);
    if (editorRef.current) editorRef.current.innerHTML = nextHtml;
    updateWord({ html: nextHtml });
  };

  return (
    <div className="flex flex-col h-full bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input ref={fileInputRef} type="file" accept=".docx,.odt,.rtf,.txt,.pdf" className="hidden" onChange={handleImportFile} />
      <input ref={pdfInputRef} type="file" accept=".pdf,application/pdf" className="hidden" onChange={handleImportFile} />
      <input ref={imgInputRef} type="file" accept="image/*" className="hidden" onChange={handleInsertImage} />

      {/* Ribbon Tabs */}
      {!printPreview && (
        <div className="no-print border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
          <div className="flex items-center justify-between px-3 pt-1.5 border-b border-slate-100 dark:border-slate-800">
            <div className="flex items-center gap-1 overflow-x-auto">
              {(['File', 'Home', 'Insert', 'Layout', 'Design', 'Review', 'View'] as RibbonTab[]).map((t) => (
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
            <div className="flex items-center gap-2 pb-1 text-xs text-slate-500">
              {data.protectedReadOnly && (
                <span className="text-amber-600 dark:text-amber-400 font-medium">Read-Only Protected</span>
              )}
              {statusMsg && <span className="text-sky-600 dark:text-sky-400 truncate max-w-xs">{statusMsg}</span>}
            </div>
          </div>

          {/* Ribbon Toolbar Controls */}
          <div className="flex flex-wrap items-center gap-1.5 px-3 py-2 min-h-[44px]">
            {tab === 'File' && (
              <>
                <button onClick={() => pdfInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-rose-600 hover:bg-rose-700 text-white whitespace-nowrap">
                  <FileText className="w-3.5 h-3.5" /> Open PDF to Edit
                </button>
                <button onClick={() => fileInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <Upload className="w-3.5 h-3.5" /> Import DOCX / ODT / RTF / TXT / PDF
                </button>
                <button onClick={() => exportWordDocx(doc.title, data)} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                  <Download className="w-3.5 h-3.5" /> Export DOCX
                </button>
                <button onClick={() => exportWordPdf(doc.title, data)} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <FileText className="w-3.5 h-3.5" /> Export PDF
                </button>
                <button onClick={() => exportWordOdt(doc.title, data)} className="px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  Export ODT
                </button>
                <button onClick={() => exportWordRtf(doc.title, data)} className="px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  Export RTF
                </button>
                <button onClick={() => exportWordTxt(doc.title, data)} className="px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  Export TXT
                </button>
                <button onClick={() => window.print()} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <Printer className="w-3.5 h-3.5" /> Print
                </button>
                <button onClick={() => onSaveSnapshot('Manual Checkpoint')} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <Save className="w-3.5 h-3.5" /> Save Version Snapshot
                </button>
              </>
            )}

            {tab === 'Home' && (
              <>
                <button onClick={() => exec('undo')} title="Undo" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Undo2 className="w-4 h-4" /></button>
                <button onClick={() => exec('redo')} title="Redo" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Redo2 className="w-4 h-4" /></button>
                <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />

                <select
                  value={fontFamily}
                  onChange={(e) => {
                    setFontFamily(e.target.value);
                    exec('fontName', e.target.value);
                  }}
                  className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="Segoe UI">Segoe UI</option>
                  <option value="Cambria">Cambria (Serif)</option>
                  <option value="Georgia">Georgia</option>
                  <option value="Consolas">Consolas (Mono)</option>
                  <option value="Arial">Arial</option>
                </select>

                <select
                  value={fontSize}
                  onChange={(e) => {
                    setFontSize(e.target.value);
                    exec('fontSize', e.target.value);
                  }}
                  className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="2">10 pt</option>
                  <option value="3">12 pt</option>
                  <option value="4">14 pt</option>
                  <option value="5">18 pt</option>
                  <option value="6">24 pt</option>
                  <option value="7">36 pt</option>
                </select>

                <select
                  defaultValue="p"
                  onChange={(e) => exec('formatBlock', e.target.value)}
                  className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="p">Normal</option>
                  <option value="h1">Heading 1</option>
                  <option value="h2">Heading 2</option>
                  <option value="h3">Heading 3</option>
                  <option value="blockquote">Quote</option>
                </select>

                <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />
                <button onClick={() => exec('bold')} title="Bold" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Bold className="w-4 h-4" /></button>
                <button onClick={() => exec('italic')} title="Italic" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Italic className="w-4 h-4" /></button>
                <button onClick={() => exec('underline')} title="Underline" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Underline className="w-4 h-4" /></button>
                <button onClick={() => exec('strikeThrough')} title="Strikethrough" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Strikethrough className="w-4 h-4" /></button>

                <label className="flex items-center gap-1 px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer text-xs" title="Text Color">
                  <span>A</span>
                  <input type="color" defaultValue="#0f172a" onChange={(e) => exec('foreColor', e.target.value)} className="w-4 h-4 p-0 border-0 bg-transparent cursor-pointer" />
                </label>
                <label className="flex items-center gap-1 px-1.5 py-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer text-xs" title="Highlight">
                  <Highlighter className="w-3.5 h-3.5" />
                  <input type="color" defaultValue="#fef08a" onChange={(e) => exec('hiliteColor', e.target.value)} className="w-4 h-4 p-0 border-0 bg-transparent cursor-pointer" />
                </label>

                <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />
                <button onClick={() => exec('justifyLeft')} title="Align Left" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignLeft className="w-4 h-4" /></button>
                <button onClick={() => exec('justifyCenter')} title="Center" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignCenter className="w-4 h-4" /></button>
                <button onClick={() => exec('justifyRight')} title="Align Right" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignRight className="w-4 h-4" /></button>
                <button onClick={() => exec('justifyFull')} title="Justify" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><AlignJustify className="w-4 h-4" /></button>

                <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />
                <button onClick={() => exec('insertUnorderedList')} title="Bullets" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><List className="w-4 h-4" /></button>
                <button onClick={() => exec('insertOrderedList')} title="Numbering" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><ListOrdered className="w-4 h-4" /></button>
                <button onClick={() => exec('indent')} title="Indent" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Indent className="w-4 h-4" /></button>
                <button onClick={() => exec('outdent')} title="Outdent" className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800"><Outdent className="w-4 h-4" /></button>

                <button onClick={() => setFindOpen((v) => !v)} className="ml-auto flex items-center gap-1 px-2.5 py-1 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <Search className="w-3.5 h-3.5" /> Find &amp; Replace
                </button>
              </>
            )}

            {tab === 'Insert' && (
              <>
                <button onClick={handleInsertTable} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <TableIcon className="w-3.5 h-3.5" /> Table (3×3)
                </button>
                <button onClick={() => imgInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <ImageIcon className="w-3.5 h-3.5" /> Image
                </button>
                <button
                  onClick={() => {
                    const url = prompt('Enter URL (https:// or local path):', 'https://');
                    if (url) exec('createLink', url);
                  }}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  <Link2 className="w-3.5 h-3.5" /> Hyperlink
                </button>
                <button
                  onClick={() =>
                    insertHtmlAtCursor(
                      '<div style="border:1px solid #94a3b8;background:#f8fafc;padding:12px 16px;margin:10px 0;border-radius:6px;"><strong>Callout Box:</strong> Enter highlighted text here.</div>'
                    )
                  }
                  className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  Text Box
                </button>
                <button
                  onClick={() =>
                    insertHtmlAtCursor(
                      '<div style="font-size:28px;font-weight:800;letter-spacing:0.04em;color:#0f6cbd;text-shadow:1px 2px 0 #cbd5e1;margin:10px 0;">WordArt Headline</div>'
                    )
                  }
                  className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  WordArt
                </button>
                <button
                  onClick={() =>
                    insertHtmlAtCursor(
                      `<div data-word-page-break="true">Page ${pageCount + 1}</div><p><br/></p>`
                    )
                  }
                  className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  Page Break
                </button>
                <button onClick={handleGenerateToc} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
                  <BookOpen className="w-3.5 h-3.5" /> Table of Contents
                </button>
                <button
                  onClick={() => {
                    const num = data.footnotes.length + 1;
                    insertHtmlAtCursor(`<sup>[${num}]</sup>`);
                    updateWord({
                      footnotes: [...data.footnotes, { id: `fn-${Date.now()}`, marker: `[${num}]`, text: `Footnote ${num} reference note.` }],
                    });
                  }}
                  className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  + Footnote
                </button>
                <select
                  defaultValue=""
                  onChange={(e) => {
                    if (e.target.value) insertHtmlAtCursor(e.target.value);
                    e.target.value = '';
                  }}
                  className="px-2 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                >
                  <option value="">Insert Symbol / Math...</option>
                  {SYMBOLS.map((s) => (
                    <option key={s} value={s}>{s}</option>
                  ))}
                  <option value="𝑓(𝑥) = ∫₀^∞ e^(−𝑥²) 𝑑𝑥">Gaussian Integral Equation</option>
                  <option value="𝑥 = (−𝑏 ± √(𝑏² − 4𝑎𝑐)) / 2𝑎">Quadratic Formula</option>
                </select>
              </>
            )}

            {tab === 'Layout' && (
              <>
                <label className="flex items-center gap-1.5 text-xs">
                  <span>Size:</span>
                  <select
                    value={data.pageSize}
                    onChange={(e) => updateWord({ pageSize: e.target.value as PageSizeKey })}
                    className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                  >
                    <option value="A4">A4 (210×297 mm)</option>
                    <option value="Letter">Letter (8.5×11 in)</option>
                    <option value="Legal">Legal (8.5×14 in)</option>
                    <option value="Custom">Custom</option>
                  </select>
                </label>

                <button
                  onClick={() => updateWord({ orientation: data.orientation === 'portrait' ? 'landscape' : 'portrait' })}
                  className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  Orientation: {data.orientation === 'portrait' ? 'Portrait' : 'Landscape'}
                </button>

                <label className="flex items-center gap-1.5 text-xs">
                  <Columns className="w-3.5 h-3.5" />
                  <select
                    value={data.columns}
                    onChange={(e) => updateWord({ columns: Number(e.target.value) as 1 | 2 | 3 })}
                    className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                  >
                    <option value={1}>1 Column</option>
                    <option value={2}>2 Columns</option>
                    <option value={3}>3 Columns</option>
                  </select>
                </label>

                <label className="flex items-center gap-1.5 text-xs">
                  <span>Margins (mm):</span>
                  <input
                    type="number"
                    min={8}
                    max={50}
                    value={data.marginsMm.left}
                    onChange={(e) => {
                      const m = Number(e.target.value) || 20;
                      updateWord({ marginsMm: { top: m, right: m, bottom: m, left: m } });
                    }}
                    className="w-14 px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 tabular-nums"
                  />
                </label>

                <label className="flex items-center gap-1.5 text-xs">
                  <span>Line Spacing:</span>
                  <select
                    value={data.lineSpacing}
                    onChange={(e) => updateWord({ lineSpacing: Number(e.target.value) })}
                    className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                  >
                    <option value={1.15}>1.15</option>
                    <option value={1.5}>1.5</option>
                    <option value={2}>2.0</option>
                  </select>
                </label>
              </>
            )}

            {tab === 'Design' && (
              <>
                <input
                  type="text"
                  placeholder="Header text..."
                  value={data.headerText}
                  onChange={(e) => updateWord({ headerText: e.target.value })}
                  className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 w-40"
                />
                <input
                  type="text"
                  placeholder="Footer text..."
                  value={data.footerText}
                  onChange={(e) => updateWord({ footerText: e.target.value })}
                  className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 w-40"
                />
                <input
                  type="text"
                  placeholder="Watermark (e.g. CONFIDENTIAL)"
                  value={data.watermarkText}
                  onChange={(e) => updateWord({ watermarkText: e.target.value })}
                  className="px-2.5 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 w-48"
                />
                <label className="flex items-center gap-1.5 text-xs cursor-pointer">
                  <input type="checkbox" checked={data.showPageNumbers} onChange={(e) => updateWord({ showPageNumbers: e.target.checked })} />
                  Page Numbers
                </label>
                <label className="flex items-center gap-1.5 text-xs">
                  <span>Page Color:</span>
                  <input type="color" value={data.pageBgColor} onChange={(e) => updateWord({ pageBgColor: e.target.value })} className="w-6 h-6 border-0 bg-transparent cursor-pointer" />
                </label>
              </>
            )}

            {tab === 'Review' && (
              <>
                <button
                  onClick={() => setSidePanel(sidePanel === 'grammar' ? 'none' : 'grammar')}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  <Sparkles className="w-3.5 h-3.5" /> Spelling &amp; Grammar ({stats.issues.length})
                </button>
                <button
                  onClick={() => updateWord({ trackChanges: !data.trackChanges })}
                  className={`px-2.5 py-1.5 text-xs rounded whitespace-nowrap ${
                    data.trackChanges ? 'bg-amber-600 text-white' : 'bg-slate-100 dark:bg-slate-800'
                  }`}
                >
                  Track Changes: {data.trackChanges ? 'ON' : 'OFF'}
                </button>
                <button
                  onClick={() => setSidePanel(sidePanel === 'comments' ? 'none' : 'comments')}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  <MessageSquare className="w-3.5 h-3.5" /> Comments ({doc.comments.length})
                </button>
                <button
                  onClick={() => setSidePanel(sidePanel === 'history' ? 'none' : 'history')}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  <History className="w-3.5 h-3.5" /> Version History ({doc.versions.length})
                </button>
                <button
                  onClick={() => setSidePanel(sidePanel === 'mailmerge' ? 'none' : 'mailmerge')}
                  className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  Mail Merge
                </button>
                <button
                  onClick={() => updateWord({ protectedReadOnly: !data.protectedReadOnly })}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
                >
                  {data.protectedReadOnly ? <Lock className="w-3.5 h-3.5 text-amber-600" /> : <Unlock className="w-3.5 h-3.5" />}
                  {data.protectedReadOnly ? 'Unlock Editing' : 'Protect Document'}
                </button>
              </>
            )}

            {tab === 'View' && (
              <>
                <button onClick={() => setSidePanel(sidePanel === 'nav' ? 'none' : 'nav')} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                  Navigation Panel
                </button>
                <button onClick={() => setShowRuler((v) => !v)} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                  {showRuler ? 'Hide Ruler' : 'Show Ruler'}
                </button>
                <button onClick={() => setPrintPreview(true)} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                  Print Preview
                </button>
                <label className="flex items-center gap-2 text-xs ml-2">
                  <span>Zoom: {data.zoom}%</span>
                  <input type="range" min={60} max={160} value={data.zoom} onChange={(e) => updateWord({ zoom: Number(e.target.value) })} />
                </label>
              </>
            )}
          </div>

          {findOpen && (
            <div className="flex items-center gap-2 px-3 py-1.5 bg-slate-50 dark:bg-slate-800/70 border-t border-slate-200 dark:border-slate-700 text-xs">
              <Search className="w-3.5 h-3.5 text-slate-400" />
              <input value={findText} onChange={(e) => setFindText(e.target.value)} placeholder="Find text..." className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" />
              <Replace className="w-3.5 h-3.5 text-slate-400 ml-1" />
              <input value={replaceText} onChange={(e) => setReplaceText(e.target.value)} placeholder="Replace with..." className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900" />
              <button onClick={handleReplaceAll} className="px-2.5 py-1 rounded bg-[var(--office-accent)] text-white font-medium">Replace All</button>
              <button onClick={() => setFindOpen(false)} className="ml-auto text-slate-500 hover:text-slate-800">Close</button>
            </div>
          )}
        </div>
      )}

      {printPreview && (
        <div className="no-print flex items-center justify-between px-4 py-2 bg-slate-900 text-white text-xs">
          <span>Print Preview — {data.pageSize} ({data.orientation})</span>
          <div className="flex items-center gap-2">
            <button onClick={() => window.print()} className="px-3 py-1 rounded bg-[var(--office-accent)]">Print</button>
            <button onClick={() => setPrintPreview(false)} className="px-3 py-1 rounded bg-slate-700">Exit Preview</button>
          </div>
        </div>
      )}

      {/* Workspace Body */}
      <div className="flex flex-1 min-h-0 overflow-hidden">
        {/* Side Panel */}
        {!printPreview && sidePanel !== 'none' && (
          <aside className="no-print w-72 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 overflow-y-auto shrink-0">
            {sidePanel === 'nav' && (
              <div>
                <h4 className="text-xs font-semibold text-slate-500 uppercase tracking-wider mb-2">Document Outline</h4>
                {headings.length === 0 ? (
                  <p className="text-xs text-slate-400">Apply Heading 1, 2, or 3 styles to build an outline.</p>
                ) : (
                  <ul className="space-y-1">
                    {headings.map((h) => (
                      <li key={h.id} className={`text-xs py-1 px-2 rounded hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer truncate ${h.level === 'h2' ? 'pl-4' : h.level === 'h3' ? 'pl-6 text-slate-500' : 'font-medium'}`}>
                        {h.text}
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            )}

            {sidePanel === 'grammar' && (
              <div className="space-y-3">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Offline Proofing</h4>
                  <span className="text-xs text-slate-500 tabular-nums">Readability: {stats.readabilityScore}/100</span>
                </div>
                {stats.issues.length === 0 ? (
                  <p className="text-xs text-emerald-600 dark:text-emerald-400">No spelling or style issues detected.</p>
                ) : (
                  stats.issues.map((iss) => (
                    <div key={iss.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-700 text-xs space-y-1.5">
                      <div className="font-medium text-slate-800 dark:text-slate-200">{iss.explanation}</div>
                      <button
                        onClick={() => applyGrammarFix(iss.match, iss.suggestion)}
                        className="px-2 py-1 rounded bg-[var(--office-accent)] text-white text-[11px]"
                      >
                        Fix to &ldquo;{iss.suggestion}&rdquo;
                      </button>
                    </div>
                  ))
                )}
              </div>
            )}

            {sidePanel === 'comments' && (
              <div className="space-y-3">
                <h4 className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Review Comments</h4>
                <div className="flex gap-1.5">
                  <input
                    value={newComment}
                    onChange={(e) => setNewComment(e.target.value)}
                    placeholder="Add review note..."
                    className="flex-1 px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
                  />
                  <button onClick={addComment} className="px-2.5 py-1 text-xs rounded bg-[var(--office-accent)] text-white">Add</button>
                </div>
                {doc.comments.map((c) => (
                  <div key={c.id} className="p-2 rounded border border-slate-200 dark:border-slate-700 text-xs space-y-1">
                    <div className="flex items-center justify-between text-[11px] text-slate-500">
                      <span className="font-medium">{c.author}</span>
                      <span>{new Date(c.createdAt).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}</span>
                    </div>
                    <p className={c.resolved ? 'line-through text-slate-400' : ''}>{c.text}</p>
                    <button
                      onClick={() =>
                        onChange({
                          ...doc,
                          comments: doc.comments.map((x) => (x.id === c.id ? { ...x, resolved: !x.resolved } : x)),
                        })
                      }
                      className="text-[11px] text-[var(--office-accent)] flex items-center gap-1"
                    >
                      <Check className="w-3 h-3" /> {c.resolved ? 'Reopen' : 'Resolve'}
                    </button>
                  </div>
                ))}
                {data.trackedChanges.length > 0 && (
                  <div className="pt-2 border-t border-slate-200 dark:border-slate-800">
                    <h5 className="text-xs font-semibold text-slate-500 mb-1.5">Tracked Edits ({data.trackedChanges.length})</h5>
                    {data.trackedChanges.slice(0, 8).map((tc) => (
                      <div key={tc.id} className="text-[11px] py-1 text-slate-600 dark:text-slate-400">
                        {tc.author} · {tc.snippet}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {sidePanel === 'history' && (
              <div className="space-y-2.5">
                <div className="flex items-center justify-between">
                  <h4 className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Version History</h4>
                  <button onClick={() => onSaveSnapshot()} className="text-xs text-[var(--office-accent)] font-medium">+ Snapshot</button>
                </div>
                {doc.versions.length === 0 ? (
                  <p className="text-xs text-slate-400">Save a snapshot to track local revisions.</p>
                ) : (
                  doc.versions.map((v) => (
                    <div key={v.id} className="p-2 rounded border border-slate-200 dark:border-slate-700 text-xs space-y-1">
                      <div className="font-medium">{v.label}</div>
                      <div className="text-[11px] text-slate-500">{new Date(v.timestamp).toLocaleString()}</div>
                      <button
                        onClick={() => {
                          const parsed = JSON.parse(v.snapshotJson) as Partial<OfficeDocument>;
                          if (parsed.wordData) {
                            if (editorRef.current) editorRef.current.innerHTML = parsed.wordData.html;
                            onChange({ ...doc, wordData: parsed.wordData, updatedAt: Date.now() });
                            setStatusMsg(`Restored ${v.label}`);
                          }
                        }}
                        className="text-[11px] text-[var(--office-accent)] font-medium"
                      >
                        Restore this version
                      </button>
                    </div>
                  ))
                )}
              </div>
            )}

            {sidePanel === 'mailmerge' && (
              <div className="space-y-3 text-xs">
                <h4 className="font-semibold text-slate-500 uppercase tracking-wider">Mail Merge Recipients</h4>
                <p className="text-slate-500">Use placeholders like <code>{'{{FirstName}}'}</code> or <code>{'{{Company}}'}</code> in your document.</p>
                {data.mailMergeRows.map((row, idx) => (
                  <div key={idx} className="p-2 rounded border border-slate-200 dark:border-slate-700 space-y-1">
                    <div className="font-medium">{row.FirstName} — {row.Company}</div>
                    <button
                      onClick={() => {
                        let merged = editorRef.current?.innerHTML || data.html;
                        for (const [k, val] of Object.entries(row)) {
                          merged = merged.split(`{{${k}}}`).join(val);
                        }
                        if (editorRef.current) editorRef.current.innerHTML = merged;
                        updateWord({ html: merged });
                        setStatusMsg(`Merged record for ${row.FirstName}`);
                      }}
                      className="text-[11px] text-[var(--office-accent)] font-medium"
                    >
                      Apply Record to Document
                    </button>
                  </div>
                ))}
              </div>
            )}
          </aside>
        )}

        {/* Document Canvas */}
        <div className="flex-1 overflow-auto p-6 pb-16">
          <div className="mx-auto flex flex-col items-center w-fit min-w-full">
            {!printPreview && showRuler && (
              <div
                className="no-print mb-2 h-5 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 flex items-center justify-between px-2 text-[9px] text-slate-400 font-mono-tabular select-none shrink-0"
                style={{ width: Math.round(pageDims.wPx * (data.zoom / 100)) }}
              >
                {Array.from({ length: 11 }, (_, i) => (
                  <span key={i}>{i * 2}cm</span>
                ))}
              </div>
            )}

            {/* Simulated Multi-Page Document Sheet (never shrinks below content height) */}
            <div
              className="word-paper-canvas relative shrink-0 flex flex-col shadow-md border border-slate-300 dark:border-slate-700 origin-top"
              style={
                {
                  width: pageDims.wPx,
                  minHeight: pageDims.hPx,
                  backgroundColor: data.pageBgColor || '#ffffff',
                  color: '#0f172a',
                  zoom: data.zoom / 100,
                  paddingTop: `${data.marginsMm.top * 3.78}px`,
                  paddingRight: `${data.marginsMm.right * 3.78}px`,
                  paddingBottom: `${data.marginsMm.bottom * 3.78}px`,
                  paddingLeft: `${data.marginsMm.left * 3.78}px`,
                  '--word-pad-x': `${data.marginsMm.left * 3.78}px`,
                } as React.CSSProperties
              }
            >
              {data.watermarkText && (
                <div className="pointer-events-none absolute inset-0 flex items-center justify-center overflow-hidden">
                  <span className="text-6xl font-bold tracking-widest text-slate-200 -rotate-35 select-none uppercase">
                    {data.watermarkText}
                  </span>
                </div>
              )}

              {data.headerText && (
                <div className="relative z-10 mb-5 text-xs text-slate-400 border-b border-slate-200 pb-1.5 shrink-0">
                  {data.headerText}
                </div>
              )}

              <div
                ref={editorRef}
                contentEditable={!data.protectedReadOnly}
                suppressContentEditableWarning
                onInput={() => syncHtmlFromDom('Text edited')}
                className="relative z-10 flex-1 outline-none min-h-[760px] text-slate-900 break-words [&_h1]:text-3xl [&_h1]:font-bold [&_h1]:text-slate-900 [&_h1]:mb-3 [&_h2]:text-xl [&_h2]:font-semibold [&_h2]:text-slate-900 [&_h2]:mt-5 [&_h2]:mb-2 [&_h3]:text-lg [&_h3]:font-semibold [&_h3]:text-slate-900 [&_p]:mb-2.5 [&_ul]:list-disc [&_ul]:pl-6 [&_ol]:list-decimal [&_ol]:pl-6 [&_table]:w-full [&_table]:border-collapse [&_table]:my-3 [&_table]:text-slate-900 [&_th]:text-slate-900 [&_td]:text-slate-900 [&_pre]:bg-slate-50 [&_pre]:p-2 [&_pre]:rounded [&_code]:text-slate-900"
                style={{
                  lineHeight: data.lineSpacing,
                  columnCount: data.columns,
                  columnGap: '28px',
                  backgroundColor: 'transparent',
                }}
              />

              {data.footnotes.length > 0 && (
                <div className="relative z-10 mt-8 pt-3 border-t border-slate-300 text-xs text-slate-600 space-y-1 shrink-0">
                  {data.footnotes.map((fn) => (
                    <div key={fn.id}>
                      <strong>{fn.marker}</strong> {fn.text}
                    </div>
                  ))}
                </div>
              )}

              {(data.footerText || data.showPageNumbers) && (
                <div className="relative z-10 mt-auto pt-4 flex items-center justify-between text-xs text-slate-400 border-t border-slate-200 shrink-0">
                  <span>{data.footerText}</span>
                  {data.showPageNumbers && (
                    <span className="tabular-nums">
                      {pageCount === 1 ? 'Page 1' : `${pageCount} pages`}
                    </span>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      </div>

      {/* Bottom Status Bar */}
      <footer className="no-print flex items-center justify-between px-4 py-1 text-[11px] bg-white dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 text-slate-500 tabular-nums">
        <div className="flex items-center gap-4">
          <span>Pages: {pageCount}</span>
          <span>Words: {stats.wordCount.toLocaleString()}</span>
          <span>Characters: {stats.charCount.toLocaleString()}</span>
          <span>Reading time: ~{stats.readingTimeMin} min</span>
        </div>
        <div className="flex items-center gap-4">
          <span>{data.pageSize} · {data.orientation}</span>
          <span>Zoom {data.zoom}%</span>
        </div>
      </footer>
    </div>
  );
};
