import React, { useCallback, useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowDown,
  ArrowUp,
  ChevronLeft,
  ChevronRight,
  Download,
  FilePlus2,
  Highlighter,
  Layers,
  Maximize2,
  MousePointer,
  PanelRight,
  Pencil,
  PenTool,
  RotateCw,
  Scissors,
  StickyNote,
  Trash2,
  Type,
  Upload,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { OfficeDocument, PdfAnnotation, PdfDocData } from '../../types/office';
import {
  base64ToUint8,
  createBlankPdf,
  exportAnnotatedPdf,
  loadPdfFromFile,
  mergePdfBuffers,
  splitPdfRange,
  uint8ToBase64,
} from '../../engines/pdfEngine';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

interface PdfStudioProps {
  doc: OfficeDocument;
  onChange: (updated: OfficeDocument) => void;
}

type PdfTool = 'select' | 'highlight' | 'draw' | 'note' | 'text' | 'signature';

const HIGHLIGHT_SWATCHES = ['#fde047', '#86efac', '#7dd3fc', '#f9a8d4'];
const INK_SWATCHES = ['#dc2626', '#0f6cbd', '#0f172a', '#16a34a'];

const PdfThumbnail: React.FC<{
  pdfProxy: pdfjsLib.PDFDocumentProxy | null;
  pageNumber1: number;
  rotation: number;
}> = ({ pdfProxy, pageNumber1, rotation }) => {
  const thumbRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    if (!pdfProxy || !thumbRef.current) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    (async () => {
      try {
        const page = await pdfProxy.getPage(pageNumber1);
        if (cancelled || !thumbRef.current) return;
        const viewport = page.getViewport({ scale: 0.24, rotation: (page.rotate + rotation) % 360 });
        const canvas = thumbRef.current;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        canvas.width = Math.max(1, Math.floor(viewport.width));
        canvas.height = Math.max(1, Math.floor(viewport.height));
        renderTask = page.render({ canvasContext: ctx, viewport, canvas });
        await renderTask.promise;
      } catch {
        // Ignore cancelled thumbnail renders
      }
    })();

    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [pdfProxy, pageNumber1, rotation]);

  return (
    <canvas
      ref={thumbRef}
      className="w-full h-auto rounded border border-slate-200 dark:border-slate-700 bg-white block"
    />
  );
};

export const PdfStudio: React.FC<PdfStudioProps> = ({ doc, onChange }) => {
  const data: PdfDocData = doc.pdfData || {
    fileName: `${doc.title}.pdf`,
    pageCount: 2,
    pageLabels: ['Page 1', 'Page 2'],
    rotations: {},
    annotations: [],
  };

  const [activePage, setActivePage] = useState(0);
  const [pageOrder, setPageOrder] = useState<number[]>(() => Array.from({ length: data.pageCount }, (_, i) => i));
  const [pdfProxy, setPdfProxy] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [pageSize, setPageSize] = useState<{ width: number; height: number }>({ width: 680, height: 880 });
  const [zoom, setZoom] = useState(1.1);
  const [tool, setTool] = useState<PdfTool>('select');
  const [activeColor, setActiveColor] = useState('#fde047');
  const [inkColor, setInkColor] = useState('#0f6cbd');
  const [stampText, setStampText] = useState('APPROVED');
  const [selectedAnnId, setSelectedAnnId] = useState<string | null>(null);
  const [editingAnnId, setEditingAnnId] = useState<string | null>(null);
  const [showInspector, setShowInspector] = useState(true);
  const [splitStart, setSplitStart] = useState(1);
  const [splitEnd, setSplitEnd] = useState(Math.max(1, data.pageCount));
  const [sigModalOpen, setSigModalOpen] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  // Drafts for live drag-to-highlight and freehand draw
  const [highlightDraft, setHighlightDraft] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const [drawDraft, setDrawDraft] = useState<{ x: number; y: number }[] | null>(null);

  const openInputRef = useRef<HTMLInputElement>(null);
  const mergeInputRef = useRef<HTMLInputElement>(null);
  const viewportScrollRef = useRef<HTMLDivElement>(null);
  const pageSurfaceRef = useRef<HTMLDivElement>(null);
  const mainCanvasRef = useRef<HTMLCanvasElement>(null);
  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const drawingSigRef = useRef(false);

  const activeOrigIdx = pageOrder[Math.min(activePage, Math.max(0, pageOrder.length - 1))] ?? 0;

  useEffect(() => {
    setPageOrder(Array.from({ length: data.pageCount }, (_, i) => i));
    setSplitEnd(Math.max(1, data.pageCount));
    setActivePage((p) => Math.min(p, Math.max(0, data.pageCount - 1)));
  }, [data.pageCount, doc.id]);

  // Create initial blank PDF if missing, and load pdf.js document proxy
  useEffect(() => {
    let cancelled = false;
    let loadingTask: pdfjsLib.PDFDocumentLoadingTask | null = null;
    let loadedProxy: pdfjsLib.PDFDocumentProxy | null = null;

    (async () => {
      if (!data.base64Pdf) {
        const blank = await createBlankPdf(doc.title, data.pageCount);
        if (!cancelled) {
          onChange({
            ...doc,
            pdfData: { ...blank, annotations: data.annotations, watermarkText: data.watermarkText },
          });
        }
        return;
      }

      try {
        const bytes = base64ToUint8(data.base64Pdf);
        loadingTask = pdfjsLib.getDocument({ data: bytes });
        const proxy = await loadingTask.promise;
        if (cancelled) {
          void proxy.cleanup();
          return;
        }
        loadedProxy = proxy;
        setPdfProxy(proxy);
      } catch (err) {
        if (!cancelled) {
          setStatusMsg(`Unable to parse PDF: ${err instanceof Error ? err.message : String(err)}`);
        }
      }
    })();

    return () => {
      cancelled = true;
      void loadingTask?.destroy();
      void loadedProxy?.cleanup();
    };
  }, [data.base64Pdf]);

  // Render active page onto high-DPI canvas
  useEffect(() => {
    if (!pdfProxy || !mainCanvasRef.current) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    (async () => {
      try {
        const pageNum = Math.max(1, Math.min(pdfProxy.numPages, activeOrigIdx + 1));
        const page = await pdfProxy.getPage(pageNum);
        if (cancelled || !mainCanvasRef.current) return;

        const rot = ((page.rotate || 0) + (data.rotations[activeOrigIdx] || 0)) % 360;
        const cssViewport = page.getViewport({ scale: zoom, rotation: rot });
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const renderViewport = page.getViewport({ scale: zoom * dpr, rotation: rot });

        const canvas = mainCanvasRef.current;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;

        canvas.width = Math.max(1, Math.floor(renderViewport.width));
        canvas.height = Math.max(1, Math.floor(renderViewport.height));
        setPageSize({ width: Math.round(cssViewport.width), height: Math.round(cssViewport.height) });

        renderTask = page.render({ canvasContext: ctx, viewport: renderViewport, canvas });
        await renderTask.promise;
      } catch {
        // Ignore cancelled renders on rapid zoom/page switch
      }
    })();

    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [pdfProxy, activeOrigIdx, zoom, data.rotations]);

  const updatePdf = useCallback(
    (patch: Partial<PdfDocData>) => {
      onChange({ ...doc, updatedAt: Date.now(), pdfData: { ...data, ...patch } });
    },
    [doc, data, onChange]
  );

  // Keyboard delete for selected annotation
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (!selectedAnnId || editingAnnId) return;
      const el = document.activeElement;
      if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA')) return;
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        updatePdf({ annotations: data.annotations.filter((a) => a.id !== selectedAnnId) });
        setSelectedAnnId(null);
      } else if (e.key === 'Escape') {
        setSelectedAnnId(null);
        setTool('select');
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [selectedAnnId, editingAnnId, data.annotations, updatePdf]);

  const handleFitWidth = async () => {
    if (!pdfProxy || !viewportScrollRef.current) return;
    const page = await pdfProxy.getPage(Math.max(1, Math.min(pdfProxy.numPages, activeOrigIdx + 1)));
    const rot = ((page.rotate || 0) + (data.rotations[activeOrigIdx] || 0)) % 360;
    const baseVp = page.getViewport({ scale: 1, rotation: rot });
    const avail = Math.max(320, viewportScrollRef.current.clientWidth - 64);
    const nextZoom = Math.max(0.5, Math.min(2.2, Math.round((avail / baseVp.width) * 20) / 20));
    setZoom(nextZoom);
  };

  const handleOpenPdf = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const loaded = await loadPdfFromFile(file);
      onChange({ ...doc, title: file.name.replace(/\.pdf$/i, ''), updatedAt: Date.now(), pdfData: loaded });
      setActivePage(0);
      setSelectedAnnId(null);
      setStatusMsg(`Opened ${file.name} (${loaded.pageCount} page${loaded.pageCount > 1 ? 's' : ''})`);
    } catch (err) {
      setStatusMsg(`Failed to open PDF: ${err instanceof Error ? err.message : String(err)}`);
    }
    e.target.value = '';
  };

  const handleMergePdfs = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    try {
      const buffers: Uint8Array[] = [];
      if (data.base64Pdf) buffers.push(base64ToUint8(data.base64Pdf));
      for (const f of files) {
        buffers.push(new Uint8Array(await f.arrayBuffer()));
      }
      const merged = await mergePdfBuffers(buffers);
      updatePdf({
        base64Pdf: uint8ToBase64(merged.bytes),
        pageCount: merged.pageCount,
        pageLabels: Array.from({ length: merged.pageCount }, (_, i) => `Page ${i + 1}`),
      });
      setStatusMsg(`Merged ${files.length} PDF file(s). Total pages: ${merged.pageCount}`);
    } catch (err) {
      setStatusMsg(`Merge error: ${err instanceof Error ? err.message : String(err)}`);
    }
    e.target.value = '';
  };

  const handleSplitDownload = async () => {
    if (!data.base64Pdf) return;
    const bytes = await splitPdfRange(data.base64Pdf, splitStart, splitEnd);
    const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = `${doc.title}_p${splitStart}-${splitEnd}.pdf`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatusMsg(`Extracted pages ${splitStart}–${splitEnd} to new PDF.`);
  };

  const handleExportAnnotated = async () => {
    const bytes = await exportAnnotatedPdf(data, pageOrder);
    const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = `${doc.title}_edited.pdf`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatusMsg('Exported edited PDF with all annotations.');
  };

  const updateAnnotation = (id: string, patch: Partial<PdfAnnotation>) => {
    updatePdf({
      annotations: data.annotations.map((a) => (a.id === id ? { ...a, ...patch } : a)),
    });
  };

  const addSignatureAnnotation = (sigDataUrl: string) => {
    const id = `ann-${Date.now()}`;
    const ann: PdfAnnotation = {
      id,
      pageIndex: activeOrigIdx,
      type: 'signature',
      x: 56,
      y: 78,
      width: 24,
      height: 7,
      dataUrl: sigDataUrl,
    };
    updatePdf({ annotations: [...data.annotations, ann] });
    setSelectedAnnId(id);
    setTool('select');
  };

  const getPctCoords = (clientX: number, clientY: number) => {
    const rect = pageSurfaceRef.current?.getBoundingClientRect();
    if (!rect || rect.width === 0 || rect.height === 0) return { x: 0, y: 0 };
    const x = Math.max(0, Math.min(100, ((clientX - rect.left) / rect.width) * 100));
    const y = Math.max(0, Math.min(100, ((clientY - rect.top) / rect.height) * 100));
    return { x, y };
  };

  const handleSurfaceMouseDown = (e: React.MouseEvent) => {
    if (tool === 'select') {
      setSelectedAnnId(null);
      setEditingAnnId(null);
      return;
    }

    e.preventDefault();
    const start = getPctCoords(e.clientX, e.clientY);

    if (tool === 'text' || tool === 'note') {
      const id = `ann-${Date.now()}`;
      const ann: PdfAnnotation = {
        id,
        pageIndex: activeOrigIdx,
        type: tool,
        x: Math.min(82, start.x),
        y: Math.min(92, start.y),
        text: tool === 'text' ? stampText || 'Text' : stampText || 'Review note...',
        fontSize: 13,
        color: tool === 'text' ? inkColor : '#b45309',
      };
      updatePdf({ annotations: [...data.annotations, ann] });
      setSelectedAnnId(id);
      setEditingAnnId(id);
      setTool('select');
      return;
    }

    if (tool === 'highlight') {
      let curBox = { x: start.x, y: start.y, w: 0, h: 0 };
      setHighlightDraft(curBox);

      const onMove = (m: MouseEvent) => {
        const pt = getPctCoords(m.clientX, m.clientY);
        curBox = {
          x: Math.min(start.x, pt.x),
          y: Math.min(start.y, pt.y),
          w: Math.abs(pt.x - start.x),
          h: Math.abs(pt.y - start.y),
        };
        setHighlightDraft(curBox);
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        setHighlightDraft(null);
        const finalW = curBox.w < 2 ? 22 : curBox.w;
        const finalH = curBox.h < 1 ? 2.6 : curBox.h;
        const id = `ann-${Date.now()}`;
        updatePdf({
          annotations: [
            ...data.annotations,
            {
              id,
              pageIndex: activeOrigIdx,
              type: 'highlight',
              x: curBox.x,
              y: curBox.y,
              width: Math.round(finalW * 10) / 10,
              height: Math.round(finalH * 10) / 10,
              color: activeColor,
            },
          ],
        });
        setSelectedAnnId(id);
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
      return;
    }

    if (tool === 'draw') {
      let pts = [start];
      setDrawDraft(pts);

      const onMove = (m: MouseEvent) => {
        const pt = getPctCoords(m.clientX, m.clientY);
        const last = pts[pts.length - 1];
        if (!last || Math.hypot(pt.x - last.x, pt.y - last.y) > 0.4) {
          pts = [...pts, pt];
          setDrawDraft(pts);
        }
      };

      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        setDrawDraft(null);
        if (pts.length > 1) {
          const xs = pts.map((p) => p.x);
          const ys = pts.map((p) => p.y);
          const id = `ann-${Date.now()}`;
          updatePdf({
            annotations: [
              ...data.annotations,
              {
                id,
                pageIndex: activeOrigIdx,
                type: 'draw',
                x: Math.min(...xs),
                y: Math.min(...ys),
                width: Math.max(1, Math.max(...xs) - Math.min(...xs)),
                height: Math.max(1, Math.max(...ys) - Math.min(...ys)),
                color: inkColor,
                points: pts,
              },
            ],
          });
          setSelectedAnnId(id);
        }
      };

      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    }
  };

  const startDragAnnotation = (e: React.MouseEvent, ann: PdfAnnotation) => {
    if (tool !== 'select' || editingAnnId === ann.id || ann.type === 'draw') return;
    e.stopPropagation();
    setSelectedAnnId(ann.id);
    const startPt = getPctCoords(e.clientX, e.clientY);
    const origX = ann.x;
    const origY = ann.y;

    const onMove = (m: MouseEvent) => {
      const curPt = getPctCoords(m.clientX, m.clientY);
      const nx = Math.max(0, Math.min(96, origX + (curPt.x - startPt.x)));
      const ny = Math.max(0, Math.min(96, origY + (curPt.y - startPt.y)));
      updateAnnotation(ann.id, { x: Math.round(nx * 10) / 10, y: Math.round(ny * 10) / 10 });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startResizeHighlight = (e: React.MouseEvent, ann: PdfAnnotation) => {
    e.stopPropagation();
    e.preventDefault();
    const startPt = getPctCoords(e.clientX, e.clientY);
    const origW = ann.width || 24;
    const origH = ann.height || 3;

    const onMove = (m: MouseEvent) => {
      const curPt = getPctCoords(m.clientX, m.clientY);
      const nw = Math.max(3, Math.min(100 - ann.x, origW + (curPt.x - startPt.x)));
      const nh = Math.max(1.5, Math.min(100 - ann.y, origH + (curPt.y - startPt.y)));
      updateAnnotation(ann.id, { width: Math.round(nw * 10) / 10, height: Math.round(nh * 10) / 10 });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const pageAnnotations = data.annotations.filter((a) => a.pageIndex === activeOrigIdx);
  const selectedAnn = data.annotations.find((a) => a.id === selectedAnnId) || null;

  return (
    <div className="flex flex-col h-full bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input ref={openInputRef} type="file" accept=".pdf" className="hidden" onChange={handleOpenPdf} />
      <input ref={mergeInputRef} type="file" accept=".pdf" multiple className="hidden" onChange={handleMergePdfs} />

      {/* Top PDF Editor Toolbar */}
      <div className="flex flex-wrap items-center gap-1.5 px-3 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
        <button onClick={() => openInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 font-medium whitespace-nowrap">
          <Upload className="w-3.5 h-3.5" /> Open PDF
        </button>
        <button onClick={() => mergeInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap">
          <FilePlus2 className="w-3.5 h-3.5" /> Merge
        </button>
        <button onClick={handleExportAnnotated} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium whitespace-nowrap">
          <Download className="w-3.5 h-3.5" /> Export PDF
        </button>

        <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />

        {/* Annotation Tool Modes */}
        <button
          onClick={() => setTool('select')}
          className={`flex items-center gap-1 px-2.5 py-1.5 rounded whitespace-nowrap ${tool === 'select' ? 'bg-slate-800 text-white dark:bg-slate-200 dark:text-slate-900' : 'bg-slate-100 dark:bg-slate-800'}`}
          title="Select & Move Annotations"
        >
          <MousePointer className="w-3.5 h-3.5" /> Select
        </button>
        <button
          onClick={() => setTool(tool === 'highlight' ? 'select' : 'highlight')}
          className={`flex items-center gap-1 px-2.5 py-1.5 rounded whitespace-nowrap ${tool === 'highlight' ? 'bg-amber-400 text-slate-900 font-medium' : 'bg-slate-100 dark:bg-slate-800'}`}
          title="Drag across PDF text to highlight"
        >
          <Highlighter className="w-3.5 h-3.5" /> Highlight
        </button>
        <button
          onClick={() => setTool(tool === 'draw' ? 'select' : 'draw')}
          className={`flex items-center gap-1 px-2.5 py-1.5 rounded whitespace-nowrap ${tool === 'draw' ? 'bg-[var(--office-accent)] text-white font-medium' : 'bg-slate-100 dark:bg-slate-800'}`}
          title="Freehand Pen Ink"
        >
          <Pencil className="w-3.5 h-3.5" /> Draw
        </button>
        <button
          onClick={() => setTool(tool === 'text' ? 'select' : 'text')}
          className={`flex items-center gap-1 px-2.5 py-1.5 rounded whitespace-nowrap ${tool === 'text' ? 'bg-[var(--office-accent)] text-white font-medium' : 'bg-slate-100 dark:bg-slate-800'}`}
          title="Click PDF page to add editable text"
        >
          <Type className="w-3.5 h-3.5" /> Text
        </button>
        <button
          onClick={() => setTool(tool === 'note' ? 'select' : 'note')}
          className={`flex items-center gap-1 px-2.5 py-1.5 rounded whitespace-nowrap ${tool === 'note' ? 'bg-[var(--office-accent)] text-white font-medium' : 'bg-slate-100 dark:bg-slate-800'}`}
          title="Click PDF page to add sticky note"
        >
          <StickyNote className="w-3.5 h-3.5" /> Note
        </button>
        <button
          onClick={() => setSigModalOpen(true)}
          className="flex items-center gap-1 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
        >
          <PenTool className="w-3.5 h-3.5" /> Sign
        </button>

        {tool === 'highlight' && (
          <div className="flex items-center gap-1 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700">
            {HIGHLIGHT_SWATCHES.map((sw) => (
              <button
                key={sw}
                onClick={() => setActiveColor(sw)}
                style={{ backgroundColor: sw }}
                className={`w-4 h-4 rounded-full border ${activeColor === sw ? 'border-slate-900 scale-110' : 'border-slate-300'}`}
              />
            ))}
          </div>
        )}

        {(tool === 'draw' || tool === 'text') && (
          <div className="flex items-center gap-1 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700">
            {INK_SWATCHES.map((sw) => (
              <button
                key={sw}
                onClick={() => setInkColor(sw)}
                style={{ backgroundColor: sw }}
                className={`w-4 h-4 rounded-full border ${inkColor === sw ? 'border-slate-400 scale-110 ring-1 ring-slate-900' : 'border-transparent'}`}
              />
            ))}
          </div>
        )}

        <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />

        <button
          onClick={() => updatePdf({ rotations: { ...data.rotations, [activeOrigIdx]: ((data.rotations[activeOrigIdx] || 0) + 90) % 360 } })}
          className="flex items-center gap-1 px-2 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
        >
          <RotateCw className="w-3.5 h-3.5" /> Rotate
        </button>

        {/* Zoom + Inspector Controls */}
        <div className="flex items-center gap-1 ml-auto">
          <button
            onClick={() => setZoom((z) => Math.max(0.5, Math.round((z - 0.15) * 100) / 100))}
            className="p-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700"
            title="Zoom Out"
          >
            <ZoomOut className="w-3.5 h-3.5" />
          </button>
          <span className="px-2 font-mono-tabular text-[11px] font-medium min-w-[44px] text-center">
            {Math.round(zoom * 100)}%
          </span>
          <button
            onClick={() => setZoom((z) => Math.min(2.4, Math.round((z + 0.15) * 100) / 100))}
            className="p-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700"
            title="Zoom In"
          >
            <ZoomIn className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={handleFitWidth}
            className="flex items-center gap-1 px-2 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700"
            title="Fit Page Width"
          >
            <Maximize2 className="w-3.5 h-3.5" /> Fit
          </button>
          <button
            onClick={() => setShowInspector((v) => !v)}
            className={`flex items-center gap-1 px-2 py-1.5 rounded ${showInspector ? 'bg-slate-800 text-white dark:bg-slate-200 dark:text-slate-900' : 'bg-slate-100 dark:bg-slate-800'}`}
            title="Toggle Properties & Page Tools"
          >
            <PanelRight className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {statusMsg && (
        <div className="px-4 py-1 text-xs bg-sky-50 dark:bg-sky-950/40 text-sky-700 dark:text-sky-300 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <span>{statusMsg}</span>
          <button onClick={() => setStatusMsg(null)} className="text-[11px] underline">Dismiss</button>
        </div>
      )}

      <div className="flex flex-1 min-h-0 overflow-hidden">
        {/* Left Thumbnail Page Organizer */}
        <aside className="w-44 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-2.5 overflow-y-auto space-y-2.5 shrink-0">
          <div className="flex items-center justify-between text-[11px] font-semibold text-slate-500 uppercase tracking-wider px-1">
            <span className="flex items-center gap-1"><Layers className="w-3.5 h-3.5" /> Pages ({pageOrder.length})</span>
          </div>
          {pageOrder.map((origIdx, orderPos) => (
            <div
              key={`${origIdx}-${orderPos}`}
              onClick={() => {
                setActivePage(orderPos);
                setSelectedAnnId(null);
              }}
              className={`group rounded-md border p-1.5 cursor-pointer transition-colors ${
                activePage === orderPos
                  ? 'border-[var(--office-accent)] ring-2 ring-[var(--office-accent)]/30 bg-sky-50/40 dark:bg-sky-950/20'
                  : 'border-slate-200 dark:border-slate-800 hover:border-slate-300'
              }`}
            >
              <PdfThumbnail pdfProxy={pdfProxy} pageNumber1={origIdx + 1} rotation={data.rotations[origIdx] || 0} />
              <div className="mt-1.5 flex items-center justify-between text-[11px] text-slate-500 px-0.5">
                <span className="font-medium tabular-nums">Page {orderPos + 1}</span>
                <div className="flex items-center gap-0.5 opacity-0 group-hover:opacity-100">
                  {orderPos > 0 && (
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        const next = [...pageOrder];
                        [next[orderPos - 1], next[orderPos]] = [next[orderPos], next[orderPos - 1]];
                        setPageOrder(next);
                        setActivePage(orderPos - 1);
                      }}
                      className="p-0.5 hover:text-[var(--office-accent)]"
                    >
                      <ArrowUp className="w-3 h-3" />
                    </button>
                  )}
                  {orderPos < pageOrder.length - 1 && (
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        const next = [...pageOrder];
                        [next[orderPos + 1], next[orderPos]] = [next[orderPos], next[orderPos + 1]];
                        setPageOrder(next);
                        setActivePage(orderPos + 1);
                      }}
                      className="p-0.5 hover:text-[var(--office-accent)]"
                    >
                      <ArrowDown className="w-3 h-3" />
                    </button>
                  )}
                  {pageOrder.length > 1 && (
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        setPageOrder(pageOrder.filter((_, idx) => idx !== orderPos));
                        setActivePage(Math.max(0, orderPos - 1));
                      }}
                      className="p-0.5 text-slate-400 hover:text-rose-600"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  )}
                </div>
              </div>
            </div>
          ))}
        </aside>

        {/* Main Real PDF Canvas + Direct Annotation Overlay */}
        <div className="flex-1 flex flex-col min-w-0 overflow-hidden bg-slate-200/75 dark:bg-slate-950">
          <div
            ref={viewportScrollRef}
            className="flex-1 overflow-auto p-6 flex flex-col items-center"
          >
            <div
              ref={pageSurfaceRef}
              onMouseDown={handleSurfaceMouseDown}
              style={{ width: pageSize.width, height: pageSize.height }}
              className={`relative bg-white shadow-xl border border-slate-300 dark:border-slate-700 shrink-0 select-none ${
                tool === 'select' ? 'cursor-default' : 'cursor-crosshair'
              }`}
            >
              {/* Rendered Real PDF Page Canvas */}
              <canvas
                ref={mainCanvasRef}
                style={{ width: pageSize.width, height: pageSize.height }}
                className="block pointer-events-none"
              />

              {/* Live Watermark Overlay */}
              {data.watermarkText && (
                <div className="pointer-events-none absolute inset-0 flex items-center justify-center overflow-hidden">
                  <span className="text-5xl font-bold text-slate-400/25 -rotate-35 uppercase tracking-widest">
                    {data.watermarkText}
                  </span>
                </div>
              )}

              {/* Freehand Vector Ink Layer */}
              <svg
                viewBox="0 0 100 100"
                preserveAspectRatio="none"
                className="pointer-events-none absolute inset-0 w-full h-full"
              >
                {pageAnnotations
                  .filter((a) => a.type === 'draw' && a.points && a.points.length > 1)
                  .map((ann) => (
                    <polyline
                      key={ann.id}
                      fill="none"
                      stroke={ann.color || '#dc2626'}
                      strokeWidth={0.45}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      points={ann.points!.map((p) => `${p.x},${p.y}`).join(' ')}
                    />
                  ))}
                {drawDraft && drawDraft.length > 1 && (
                  <polyline
                    fill="none"
                    stroke={inkColor}
                    strokeWidth={0.45}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    points={drawDraft.map((p) => `${p.x},${p.y}`).join(' ')}
                  />
                )}
              </svg>

              {/* Live Highlight Drag Preview */}
              {highlightDraft && (
                <div
                  style={{
                    left: `${highlightDraft.x}%`,
                    top: `${highlightDraft.y}%`,
                    width: `${highlightDraft.w}%`,
                    height: `${highlightDraft.h}%`,
                    backgroundColor: activeColor,
                  }}
                  className="pointer-events-none absolute opacity-45 rounded-xs border border-amber-500/50"
                />
              )}

              {/* Interactive Annotations Overlay */}
              {pageAnnotations
                .filter((a) => a.type !== 'draw')
                .map((ann) => {
                  const isSel = selectedAnnId === ann.id;
                  const isEditing = editingAnnId === ann.id;

                  if (ann.type === 'highlight') {
                    return (
                      <div
                        key={ann.id}
                        onMouseDown={(e) => startDragAnnotation(e, ann)}
                        style={{
                          left: `${ann.x}%`,
                          top: `${ann.y}%`,
                          width: `${ann.width || 24}%`,
                          height: `${ann.height || 2.8}%`,
                          backgroundColor: ann.color || '#fde047',
                        }}
                        className={`group absolute opacity-45 rounded-xs z-10 ${
                          tool === 'select' ? 'cursor-move' : 'pointer-events-none'
                        } ${isSel ? 'ring-2 ring-[var(--office-accent)] opacity-60' : ''}`}
                      >
                        {isSel && (
                          <>
                            <button
                              onClick={(e) => {
                                e.stopPropagation();
                                updatePdf({ annotations: data.annotations.filter((x) => x.id !== ann.id) });
                                setSelectedAnnId(null);
                              }}
                              className="absolute -top-2.5 -right-2.5 w-4 h-4 rounded-full bg-rose-600 text-white text-[10px] flex items-center justify-center shadow"
                            >
                              ×
                            </button>
                            <div
                              onMouseDown={(e) => startResizeHighlight(e, ann)}
                              className="absolute -bottom-1 -right-1 w-2.5 h-2.5 bg-[var(--office-accent)] border border-white cursor-se-resize"
                            />
                          </>
                        )}
                      </div>
                    );
                  }

                  return (
                    <div
                      key={ann.id}
                      onMouseDown={(e) => startDragAnnotation(e, ann)}
                      onDoubleClick={(e) => {
                        if (ann.type === 'text' || ann.type === 'note') {
                          e.stopPropagation();
                          setSelectedAnnId(ann.id);
                          setEditingAnnId(ann.id);
                        }
                      }}
                      style={{ left: `${ann.x}%`, top: `${ann.y}%` }}
                      className={`group absolute z-20 ${
                        tool === 'select' ? (isEditing ? 'cursor-text' : 'cursor-move') : 'pointer-events-none'
                      } ${isSel ? 'ring-2 ring-[var(--office-accent)] rounded' : ''}`}
                    >
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          updatePdf({ annotations: data.annotations.filter((x) => x.id !== ann.id) });
                          if (selectedAnnId === ann.id) setSelectedAnnId(null);
                        }}
                        title="Remove annotation"
                        className={`${isSel ? 'flex' : 'hidden group-hover:flex'} absolute -top-2.5 -right-2.5 w-4 h-4 rounded-full bg-rose-600 text-white text-[10px] items-center justify-center shadow z-30`}
                      >
                        ×
                      </button>

                      {(ann.type === 'note' || ann.type === 'text') &&
                        (isEditing ? (
                          <input
                            autoFocus
                            value={ann.text || ''}
                            onChange={(e) => updateAnnotation(ann.id, { text: e.target.value })}
                            onBlur={() => setEditingAnnId(null)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter' || e.key === 'Escape') setEditingAnnId(null);
                            }}
                            style={{ fontSize: ann.fontSize || 13, color: ann.type === 'text' ? ann.color || '#0f6cbd' : '#78350f' }}
                            className="px-2 py-0.5 rounded bg-white border border-[var(--office-accent)] outline-none shadow-sm min-w-[110px]"
                          />
                        ) : (
                          <div
                            style={{
                              fontSize: ann.fontSize || 13,
                              color: ann.type === 'text' ? ann.color || '#0f6cbd' : '#78350f',
                            }}
                            className={`px-2 py-0.5 rounded font-semibold whitespace-pre-wrap ${
                              ann.type === 'note'
                                ? 'bg-amber-100/95 border border-amber-300 shadow-sm max-w-[200px]'
                                : 'bg-white/80 border border-sky-200/80 shadow-xs'
                            }`}
                          >
                            {ann.text}
                          </div>
                        ))}

                      {ann.type === 'signature' && ann.dataUrl && (
                        <img
                          src={ann.dataUrl}
                          alt="Signature"
                          className="h-14 w-auto object-contain pointer-events-none"
                        />
                      )}
                    </div>
                  );
                })}
            </div>
          </div>

          {/* Bottom Page Navigation & Hint Bar */}
          <div className="flex items-center justify-between px-4 py-1.5 bg-white dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 text-xs">
            <span className="text-slate-500 truncate">
              {tool === 'select'
                ? 'Click annotations to move or press Delete. Double-click text/notes to edit.'
                : tool === 'highlight'
                ? 'Drag directly across text on the PDF page to highlight.'
                : tool === 'draw'
                ? 'Drag smoothly on the PDF page to draw ink strokes.'
                : `Click anywhere on the PDF page to place ${tool}.`}
            </span>
            <div className="flex items-center gap-2 shrink-0">
              <button
                disabled={activePage === 0}
                onClick={() => setActivePage((p) => Math.max(0, p - 1))}
                className="p-1 rounded bg-slate-100 dark:bg-slate-800 disabled:opacity-40"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
              </button>
              <span className="font-mono-tabular font-medium">
                Page {activePage + 1} of {pageOrder.length}
              </span>
              <button
                disabled={activePage >= pageOrder.length - 1}
                onClick={() => setActivePage((p) => Math.min(pageOrder.length - 1, p + 1))}
                className="p-1 rounded bg-slate-100 dark:bg-slate-800 disabled:opacity-40"
              >
                <ChevronRight className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>
        </div>

        {/* Right Inspector & Page Tools */}
        {showInspector && (
          <aside className="w-72 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3.5 overflow-y-auto shrink-0 space-y-5 text-xs">
            {/* Selected Annotation Properties */}
            <div>
              <h4 className="font-semibold text-slate-500 uppercase tracking-wider mb-2">Annotation Properties</h4>
              {!selectedAnn ? (
                <p className="text-slate-400 leading-relaxed">
                  Select a tool above to annotate directly on the PDF page, or click an existing annotation to customize or delete it.
                </p>
              ) : (
                <div className="space-y-2.5 p-2.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60">
                  <div className="flex items-center justify-between font-medium capitalize">
                    <span>{selectedAnn.type}</span>
                    <button
                      onClick={() => {
                        updatePdf({ annotations: data.annotations.filter((x) => x.id !== selectedAnn.id) });
                        setSelectedAnnId(null);
                      }}
                      className="text-rose-600 hover:underline"
                    >
                      Delete
                    </button>
                  </div>
                  {(selectedAnn.type === 'text' || selectedAnn.type === 'note') && (
                    <>
                      <textarea
                        rows={3}
                        value={selectedAnn.text || ''}
                        onChange={(e) => updateAnnotation(selectedAnn.id, { text: e.target.value })}
                        className="w-full p-2 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900"
                      />
                      <label className="block">
                        <span className="text-[11px] text-slate-500">Font Size</span>
                        <input
                          type="number"
                          min={9}
                          max={36}
                          value={selectedAnn.fontSize || 13}
                          onChange={(e) => updateAnnotation(selectedAnn.id, { fontSize: Number(e.target.value) })}
                          className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 tabular-nums"
                        />
                      </label>
                    </>
                  )}
                  {(selectedAnn.type === 'highlight' || selectedAnn.type === 'text' || selectedAnn.type === 'draw') && (
                    <div className="flex items-center justify-between">
                      <span>Color</span>
                      <input
                        type="color"
                        value={selectedAnn.color || '#fde047'}
                        onChange={(e) => updateAnnotation(selectedAnn.id, { color: e.target.value })}
                      />
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* Stamp Default & Watermark */}
            <div className="pt-3 border-t border-slate-200 dark:border-slate-800 space-y-2.5">
              <h4 className="font-semibold text-slate-500 uppercase tracking-wider">Page Options</h4>
              <label className="block">
                <span className="text-[11px] text-slate-500">Default Stamp / Note Text</span>
                <input
                  value={stampText}
                  onChange={(e) => setStampText(e.target.value)}
                  placeholder="APPROVED"
                  className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
              </label>
              <label className="block">
                <span className="text-[11px] text-slate-500">Page Watermark</span>
                <input
                  value={data.watermarkText || ''}
                  onChange={(e) => updatePdf({ watermarkText: e.target.value })}
                  placeholder="e.g. CONFIDENTIAL"
                  className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                />
              </label>
            </div>

            {/* Split / Extract Pages */}
            <div className="pt-3 border-t border-slate-200 dark:border-slate-800 space-y-2">
              <h4 className="font-semibold text-slate-500 uppercase tracking-wider flex items-center gap-1">
                <Scissors className="w-3.5 h-3.5" /> Extract Page Range
              </h4>
              <div className="flex items-center gap-1.5">
                <input
                  type="number"
                  min={1}
                  max={data.pageCount}
                  value={splitStart}
                  onChange={(e) => setSplitStart(Number(e.target.value))}
                  className="w-14 px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                />
                <span>to</span>
                <input
                  type="number"
                  min={1}
                  max={data.pageCount}
                  value={splitEnd}
                  onChange={(e) => setSplitEnd(Number(e.target.value))}
                  className="w-14 px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                />
                <button
                  onClick={handleSplitDownload}
                  className="flex-1 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 font-medium"
                >
                  Extract
                </button>
              </div>
            </div>

            {/* Annotations List */}
            <div className="pt-3 border-t border-slate-200 dark:border-slate-800 space-y-1.5">
              <h4 className="font-semibold text-slate-500 uppercase tracking-wider">
                Page Annotations ({pageAnnotations.length})
              </h4>
              {pageAnnotations.length === 0 ? (
                <p className="text-slate-400">No annotations on Page {activePage + 1}.</p>
              ) : (
                pageAnnotations.map((ann) => (
                  <div
                    key={ann.id}
                    onClick={() => setSelectedAnnId(ann.id)}
                    className={`flex items-center justify-between px-2 py-1.5 rounded border cursor-pointer ${
                      selectedAnnId === ann.id
                        ? 'border-[var(--office-accent)] bg-sky-50 dark:bg-sky-950/40'
                        : 'border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/50'
                    }`}
                  >
                    <span className="truncate capitalize">
                      {ann.type}: {ann.text || (ann.type === 'draw' ? 'Ink stroke' : 'Marked region')}
                    </span>
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        updatePdf({ annotations: data.annotations.filter((x) => x.id !== ann.id) });
                        if (selectedAnnId === ann.id) setSelectedAnnId(null);
                      }}
                      className="text-slate-400 hover:text-rose-600 ml-2"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                ))
              )}
            </div>
          </aside>
        )}
      </div>

      {/* Signature Pad Modal */}
      {sigModalOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white dark:bg-slate-900 rounded-lg border border-slate-200 dark:border-slate-800 p-4 w-full max-w-md space-y-3">
            <h4 className="text-sm font-semibold">Draw Handwritten Signature</h4>
            <canvas
              ref={sigCanvasRef}
              width={400}
              height={160}
              onMouseDown={(e) => {
                drawingSigRef.current = true;
                const ctx = sigCanvasRef.current?.getContext('2d');
                const rect = e.currentTarget.getBoundingClientRect();
                ctx?.beginPath();
                ctx?.moveTo(e.clientX - rect.left, e.clientY - rect.top);
              }}
              onMouseMove={(e) => {
                if (!drawingSigRef.current) return;
                const ctx = sigCanvasRef.current?.getContext('2d');
                const rect = e.currentTarget.getBoundingClientRect();
                if (ctx) {
                  ctx.lineWidth = 2.5;
                  ctx.strokeStyle = '#0f172a';
                  ctx.lineTo(e.clientX - rect.left, e.clientY - rect.top);
                  ctx.stroke();
                }
              }}
              onMouseUp={() => (drawingSigRef.current = false)}
              className="w-full h-40 bg-slate-50 border border-slate-300 rounded cursor-crosshair"
            />
            <div className="flex justify-end gap-2 text-xs">
              <button
                onClick={() => {
                  const ctx = sigCanvasRef.current?.getContext('2d');
                  ctx?.clearRect(0, 0, 400, 160);
                }}
                className="px-3 py-1.5 rounded bg-slate-100 dark:bg-slate-800"
              >
                Clear
              </button>
              <button onClick={() => setSigModalOpen(false)} className="px-3 py-1.5 rounded bg-slate-100 dark:bg-slate-800">
                Cancel
              </button>
              <button
                onClick={() => {
                  const url = sigCanvasRef.current?.toDataURL('image/png');
                  if (url) addSignatureAnnotation(url);
                  setSigModalOpen(false);
                }}
                className="px-3 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
              >
                Stamp Signature
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
