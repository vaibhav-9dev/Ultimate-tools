import React, { useCallback, useEffect, useRef, useState } from 'react';
import JSZip from 'jszip';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ChevronLeft,
  ChevronRight,
  Copy,
  Crop,
  Download,
  FileArchive,
  FileDown,
  FileImage,
  FilePlus2,
  FileText,
  FileType,
  Hash,
  Highlighter,
  ImagePlus,
  Layers,
  LayoutGrid,
  Maximize2,
  Minimize2,
  MousePointer,
  PanelRight,
  Pencil,
  PenTool,
  Plus,
  RotateCcw,
  RotateCw,
  Scissors,
  ShieldCheck,
  Sparkles,
  Stamp,
  StickyNote,
  Trash2,
  Type,
  Unlock,
  Upload,
  Wrench,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type {
  OfficeDocument,
  PdfAnnotation,
  PdfDocData,
  PdfPageNumberOptions,
  PdfWatermarkOptions,
  WordDocData,
} from '../../types/office';
import {
  base64ToUint8,
  compressPdfClientSide,
  convertImagesToPdf,
  convertPdfToImages,
  convertPdfToWordHtml,
  createBlankPdf,
  cropPdfMargins,
  duplicatePageInPdf,
  exportAnnotatedPdf,
  extractPlainTextFromPdf,
  formatByteSize,
  insertBlankPageIntoPdf,
  loadPdfFromFile,
  mergePdfBuffers,
  removePagesFromPdf,
  splitPdfAllPagesZip,
  splitPdfRange,
  uint8ToBase64,
  unlockOrRepairPdf,
} from '../../engines/pdfEngine';
import { exportWordDocx } from '../../engines/officeInterop';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

interface PdfStudioProps {
  doc: OfficeDocument;
  onChange: (updated: OfficeDocument) => void;
  onOpenInWord?: (title: string, wordData: Partial<WordDocData>, sourcePageCount: number) => void;
}

type PdfTool = 'select' | 'highlight' | 'draw' | 'note' | 'text' | 'signature';
type StudioMode = 'edit' | 'organize' | 'tools';
type ActiveToolPanel =
  | null
  | 'split'
  | 'compress'
  | 'remove'
  | 'pdf2img'
  | 'img2pdf'
  | 'watermark'
  | 'pagenumbers'
  | 'crop'
  | 'pdf2word';

const HIGHLIGHT_SWATCHES = ['#fde047', '#86efac', '#7dd3fc', '#f9a8d4'];
const INK_SWATCHES = ['#dc2626', '#0f6cbd', '#0f172a', '#16a34a'];

const DEFAULT_PAGE_NUMBERS: PdfPageNumberOptions = {
  enabled: false,
  position: 'bottom-center',
  format: 'x-of-n',
  startNumber: 1,
  fontSize: 10,
};

const DEFAULT_WATERMARK: PdfWatermarkOptions = {
  text: '',
  opacity: 0.22,
  fontSize: 44,
  color: '#64748b',
  angle: 35,
};

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

const PdfThumbnail: React.FC<{
  pdfProxy: pdfjsLib.PDFDocumentProxy | null;
  pageNumber1: number;
  rotation: number;
  scale?: number;
}> = ({ pdfProxy, pageNumber1, rotation, scale = 0.24 }) => {
  const thumbRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    if (!pdfProxy || !thumbRef.current) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    (async () => {
      try {
        const page = await pdfProxy.getPage(Math.max(1, Math.min(pdfProxy.numPages, pageNumber1)));
        if (cancelled || !thumbRef.current) return;
        const viewport = page.getViewport({ scale, rotation: (page.rotate + rotation) % 360 });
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
  }, [pdfProxy, pageNumber1, rotation, scale]);

  return (
    <canvas
      ref={thumbRef}
      className="w-full h-auto rounded border border-slate-200 dark:border-slate-700 bg-white block"
    />
  );
};

export const PdfStudio: React.FC<PdfStudioProps> = ({ doc, onChange, onOpenInWord }) => {
  const data: PdfDocData = doc.pdfData || {
    fileName: `${doc.title}.pdf`,
    pageCount: 2,
    pageLabels: ['Page 1', 'Page 2'],
    rotations: {},
    annotations: [],
  };

  const [mode, setMode] = useState<StudioMode>('edit');
  const [activeToolPanel, setActiveToolPanel] = useState<ActiveToolPanel>(null);
  const [activePage, setActivePage] = useState(0);
  const [pageOrder, setPageOrder] = useState<number[]>(() => Array.from({ length: data.pageCount }, (_, i) => i));
  const [pdfProxy, setPdfProxy] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [pageSize, setPageSize] = useState<{ width: number; height: number }>({ width: 680, height: 880 });
  const [zoom, setZoom] = useState(1.05);
  const [tool, setTool] = useState<PdfTool>('select');
  const [activeColor, setActiveColor] = useState('#fde047');
  const [inkColor, setInkColor] = useState('#0f6cbd');
  const [stampText, setStampText] = useState('APPROVED');
  const [selectedAnnId, setSelectedAnnId] = useState<string | null>(null);
  const [editingAnnId, setEditingAnnId] = useState<string | null>(null);
  const [showInspector, setShowInspector] = useState(true);
  const [splitStart, setSplitStart] = useState(1);
  const [splitEnd, setSplitEnd] = useState(Math.max(1, data.pageCount));
  const [removeExpr, setRemoveExpr] = useState('');
  const [compressLevel, setCompressLevel] = useState<'extreme' | 'recommended' | 'less'>('recommended');
  const [compressResult, setCompressResult] = useState<{ before: number; after: number; bytes: Uint8Array } | null>(null);
  const [imgExportFormat, setImgExportFormat] = useState<'png' | 'jpeg'>('png');
  const [img2PdfMode, setImg2PdfMode] = useState<'fit' | 'a4-portrait' | 'a4-landscape'>('a4-portrait');
  const [cropMarginPt, setCropMarginPt] = useState(24);
  const [reflowIncludeBreaks, setReflowIncludeBreaks] = useState(true);
  const [reflowAsImages, setReflowAsImages] = useState(false);
  const [busyLabel, setBusyLabel] = useState<string | null>(null);
  const [busyPct, setBusyPct] = useState<number>(0);
  const [sigModalOpen, setSigModalOpen] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  const [highlightDraft, setHighlightDraft] = useState<{ x: number; y: number; w: number; h: number } | null>(null);
  const [drawDraft, setDrawDraft] = useState<{ x: number; y: number }[] | null>(null);

  const openInputRef = useRef<HTMLInputElement>(null);
  const mergeInputRef = useRef<HTMLInputElement>(null);
  const img2PdfInputRef = useRef<HTMLInputElement>(null);
  const viewportScrollRef = useRef<HTMLDivElement>(null);
  const pageSurfaceRef = useRef<HTMLDivElement>(null);
  const mainCanvasRef = useRef<HTMLCanvasElement>(null);
  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const drawingSigRef = useRef(false);

  const activeOrigIdx = pageOrder[Math.min(activePage, Math.max(0, pageOrder.length - 1))] ?? 0;
  const approxFileBytes = data.base64Pdf ? Math.floor((data.base64Pdf.length * 3) / 4) : 0;
  const pageNumbers: PdfPageNumberOptions = data.pageNumbers || DEFAULT_PAGE_NUMBERS;
  const wmOptions: PdfWatermarkOptions = data.watermarkOptions || {
    ...DEFAULT_WATERMARK,
    text: data.watermarkText || '',
  };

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
    if (mode !== 'edit' || !pdfProxy || !mainCanvasRef.current) return;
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
  }, [mode, pdfProxy, activeOrigIdx, zoom, data.rotations]);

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
      if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.tagName === 'SELECT')) return;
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
      setCompressResult(null);
      setStatusMsg(`Opened ${file.name} (${loaded.pageCount} page${loaded.pageCount > 1 ? 's' : ''})`);
    } catch (err) {
      setStatusMsg(`Failed to open PDF: ${err instanceof Error ? err.message : String(err)}`);
    }
    e.target.value = '';
  };

  const handleMergePdfs = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setBusyLabel(`Merging ${files.length} PDF file(s)...`);
    setBusyPct(50);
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
    } finally {
      setBusyLabel(null);
      setBusyPct(0);
    }
    e.target.value = '';
  };

  const handleOpenInWordReflow = async (downloadDocxOnly = false) => {
    if (!data.base64Pdf) return;
    setBusyLabel(downloadDocxOnly ? 'Converting PDF to DOCX...' : 'Reflowing PDF into editable Word document...');
    setBusyPct(40);
    try {
      const res = await convertPdfToWordHtml(data.base64Pdf, {
        includePageBreaks: reflowIncludeBreaks,
        includePageImagesFallback: reflowAsImages,
      });
      setBusyPct(100);
      if (downloadDocxOnly) {
        await exportWordDocx(doc.title, {
          html: res.html,
          pageSize: 'A4',
          orientation: res.wordData.orientation || 'portrait',
          marginsMm: { top: 20, right: 20, bottom: 20, left: 20 },
          columns: 1,
          headerText: '',
          footerText: '',
          showPageNumbers: true,
          watermarkText: '',
          pageBgColor: '#ffffff',
          lineSpacing: 1.4,
          trackChanges: false,
          trackedChanges: [],
          footnotes: [],
          endnotes: [],
          protectedReadOnly: false,
          zoom: 100,
          mailMergeHeaders: [],
          mailMergeRows: [],
        });
        setStatusMsg(`Downloaded ${doc.title}.docx (${res.pageCount} pages converted).`);
      } else if (onOpenInWord) {
        onOpenInWord(doc.title, res.wordData, res.pageCount);
        setActiveToolPanel(null);
      }
    } catch (err) {
      setStatusMsg(`PDF to Word conversion failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
      setBusyPct(0);
    }
  };

  const handleSplitDownload = async () => {
    if (!data.base64Pdf) return;
    const bytes = await splitPdfRange(data.base64Pdf, splitStart, splitEnd);
    downloadBlob(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), `${doc.title}_p${splitStart}-${splitEnd}.pdf`);
    setStatusMsg(`Extracted pages ${splitStart}–${splitEnd} to new PDF.`);
  };

  const handleSplitAllZip = async () => {
    if (!data.base64Pdf) return;
    setBusyLabel('Splitting every page into ZIP...');
    try {
      const zipBlob = await splitPdfAllPagesZip(data.base64Pdf, doc.title);
      downloadBlob(zipBlob, `${doc.title}_split_pages.zip`);
      setStatusMsg(`Exported all ${data.pageCount} pages as separate PDFs inside a ZIP archive.`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleRemovePages = async () => {
    if (!data.base64Pdf || !removeExpr.trim()) return;
    try {
      const res = await removePagesFromPdf(data.base64Pdf, removeExpr);
      updatePdf({
        base64Pdf: uint8ToBase64(res.bytes),
        pageCount: res.pageCount,
        pageLabels: Array.from({ length: res.pageCount }, (_, i) => `Page ${i + 1}`),
      });
      setRemoveExpr('');
      setActiveToolPanel(null);
      setStatusMsg(`Removed ${res.removed} page(s). ${res.pageCount} page(s) remain.`);
    } catch (err) {
      setStatusMsg(err instanceof Error ? err.message : String(err));
    }
  };

  const handleCompressPdf = async () => {
    if (!data.base64Pdf) return;
    setBusyLabel('Compressing PDF pages...');
    setBusyPct(0);
    try {
      const res = await compressPdfClientSide(data.base64Pdf, compressLevel, (p) => setBusyPct(p));
      setCompressResult({ before: res.beforeBytes, after: res.afterBytes, bytes: res.bytes });
      const saved = res.beforeBytes > 0 ? Math.round(((res.beforeBytes - res.afterBytes) / res.beforeBytes) * 100) : 0;
      setStatusMsg(
        `Compressed: ${formatByteSize(res.beforeBytes)} → ${formatByteSize(res.afterBytes)} (${
          saved >= 0 ? `${saved}% smaller` : 're-encoded'
        }).`
      );
    } catch (err) {
      setStatusMsg(`Compress error: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
      setBusyPct(0);
    }
  };

  const handlePdfToImages = async () => {
    if (!data.base64Pdf) return;
    setBusyLabel(`Rendering pages as ${imgExportFormat.toUpperCase()}...`);
    setBusyPct(0);
    try {
      const imgs = await convertPdfToImages(data.base64Pdf, imgExportFormat, 1.75, (p) => setBusyPct(p));
      if (imgs.length === 1) {
        downloadBlob(imgs[0].blob, `${doc.title}_${imgs[0].fileName}`);
      } else {
        const zip = new JSZip();
        imgs.forEach((im) => zip.file(im.fileName, im.blob));
        const blob = await zip.generateAsync({ type: 'blob' });
        downloadBlob(blob, `${doc.title}_${imgExportFormat}_pages.zip`);
      }
      setStatusMsg(`Exported ${imgs.length} page image(s) as ${imgExportFormat.toUpperCase()}.`);
    } catch (err) {
      setStatusMsg(`Export images failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
      setBusyPct(0);
    }
  };

  const handleImagesToPdf = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setBusyLabel(`Converting ${files.length} image(s) to PDF...`);
    try {
      const res = await convertImagesToPdf(files, img2PdfMode, 24);
      updatePdf({
        base64Pdf: uint8ToBase64(res.bytes),
        pageCount: res.pageCount,
        pageLabels: Array.from({ length: res.pageCount }, (_, i) => `Page ${i + 1}`),
        annotations: [],
        rotations: {},
      });
      setActivePage(0);
      setActiveToolPanel(null);
      setMode('edit');
      setStatusMsg(`Created ${res.pageCount}-page PDF from ${files.length} image(s).`);
    } catch (err) {
      setStatusMsg(`Images to PDF failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
    }
    e.target.value = '';
  };

  const handleExtractTxt = async () => {
    if (!data.base64Pdf) return;
    setBusyLabel('Extracting text from PDF...');
    try {
      const res = await extractPlainTextFromPdf(data.base64Pdf);
      downloadBlob(new Blob([res.text], { type: 'text/plain;charset=utf-8' }), `${doc.title}.txt`);
      setStatusMsg(`Extracted selectable text from ${res.pageCount} page(s) to ${doc.title}.txt.`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleUnlockRepair = async (label: string) => {
    if (!data.base64Pdf) return;
    setBusyLabel(`${label}...`);
    try {
      const bytes = await unlockOrRepairPdf(data.base64Pdf);
      updatePdf({ base64Pdf: uint8ToBase64(bytes) });
      downloadBlob(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), `${doc.title}_repaired.pdf`);
      setStatusMsg(`${label} complete. Rebuilt clean PDF downloaded.`);
    } catch (err) {
      setStatusMsg(`${label} error: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      setBusyLabel(null);
    }
  };

  const handleCropMargins = async () => {
    if (!data.base64Pdf) return;
    try {
      const bytes = await cropPdfMargins(data.base64Pdf, cropMarginPt);
      updatePdf({ base64Pdf: uint8ToBase64(bytes) });
      setActiveToolPanel(null);
      setStatusMsg(`Trimmed ${cropMarginPt}pt margins across all pages.`);
    } catch (err) {
      setStatusMsg(`Crop error: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const handleInsertBlankPage = async (afterIdx: number) => {
    if (!data.base64Pdf) return;
    const res = await insertBlankPageIntoPdf(data.base64Pdf, afterIdx);
    updatePdf({
      base64Pdf: uint8ToBase64(res.bytes),
      pageCount: res.pageCount,
      pageLabels: Array.from({ length: res.pageCount }, (_, i) => `Page ${i + 1}`),
    });
    setStatusMsg(`Inserted blank page after Page ${afterIdx + 1}.`);
  };

  const handleDuplicatePage = async (pageIdx: number) => {
    if (!data.base64Pdf) return;
    const res = await duplicatePageInPdf(data.base64Pdf, pageIdx);
    updatePdf({
      base64Pdf: uint8ToBase64(res.bytes),
      pageCount: res.pageCount,
      pageLabels: Array.from({ length: res.pageCount }, (_, i) => `Page ${i + 1}`),
    });
    setStatusMsg(`Duplicated Page ${pageIdx + 1}.`);
  };

  const handleRotateAllPages = (delta: number) => {
    const nextRot: Record<number, number> = { ...data.rotations };
    for (let i = 0; i < data.pageCount; i++) {
      nextRot[i] = ((nextRot[i] || 0) + delta + 360) % 360;
    }
    updatePdf({ rotations: nextRot });
    setStatusMsg(`Rotated all pages by ${delta > 0 ? '+' : ''}${delta}°.`);
  };

  const handleExportAnnotated = async (flattenIntoWorkspace = false) => {
    const bytes = await exportAnnotatedPdf(data, pageOrder);
    if (flattenIntoWorkspace) {
      updatePdf({
        base64Pdf: uint8ToBase64(bytes),
        annotations: [],
        rotations: {},
        pageCount: pageOrder.length,
        pageLabels: Array.from({ length: pageOrder.length }, (_, i) => `Page ${i + 1}`),
      });
      setPageOrder(Array.from({ length: pageOrder.length }, (_, i) => i));
      setStatusMsg('Flattened annotations, watermark, and page numbers into the PDF.');
      return;
    }
    downloadBlob(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), `${doc.title}_edited.pdf`);
    setStatusMsg('Exported edited PDF with all annotations, watermarks, and page numbers.');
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
    setMode('edit');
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
  const pageNumLabel =
    pageNumbers.format === 'page-x'
      ? `Page ${pageNumbers.startNumber + activePage}`
      : pageNumbers.format === 'x-of-n'
      ? `${pageNumbers.startNumber + activePage} / ${pageOrder.length + pageNumbers.startNumber - 1}`
      : `${pageNumbers.startNumber + activePage}`;

  const toolCards: {
    id: string;
    category: 'Convert' | 'Organize' | 'Optimize' | 'Edit & Security';
    title: string;
    desc: string;
    icon: React.ReactNode;
    onClick: () => void;
  }[] = [
    {
      id: 'edit-in-word',
      category: 'Convert',
      title: 'Edit in Word',
      desc: 'Reflow headings, paragraphs, lists, and tables into Ultimate Word for free editing.',
      icon: <FileText className="w-5 h-5 text-sky-600 dark:text-sky-400" />,
      onClick: () => setActiveToolPanel('pdf2word'),
    },
    {
      id: 'pdf-to-docx',
      category: 'Convert',
      title: 'PDF to Word (.docx)',
      desc: 'Convert this PDF straight into a downloadable Word document offline.',
      icon: <FileType className="w-5 h-5 text-sky-600 dark:text-sky-400" />,
      onClick: () => void handleOpenInWordReflow(true),
    },
    {
      id: 'pdf-to-img',
      category: 'Convert',
      title: 'PDF to JPG / PNG',
      desc: 'Export every page as crisp high-DPI images (bundled into a ZIP for multi-page PDFs).',
      icon: <FileImage className="w-5 h-5 text-amber-600 dark:text-amber-400" />,
      onClick: () => setActiveToolPanel('pdf2img'),
    },
    {
      id: 'img-to-pdf',
      category: 'Convert',
      title: 'JPG / PNG to PDF',
      desc: 'Combine one or more images into a clean, sized PDF document.',
      icon: <ImagePlus className="w-5 h-5 text-emerald-600 dark:text-emerald-400" />,
      onClick: () => setActiveToolPanel('img2pdf'),
    },
    {
      id: 'pdf-to-txt',
      category: 'Convert',
      title: 'PDF to Text (.txt)',
      desc: 'Extract selectable text from every page with page markers.',
      icon: <FileDown className="w-5 h-5 text-slate-600 dark:text-slate-300" />,
      onClick: () => void handleExtractTxt(),
    },
    {
      id: 'merge',
      category: 'Organize',
      title: 'Merge PDFs',
      desc: 'Append one or more PDF files directly into this document.',
      icon: <FilePlus2 className="w-5 h-5 text-rose-600 dark:text-rose-400" />,
      onClick: () => mergeInputRef.current?.click(),
    },
    {
      id: 'split',
      category: 'Organize',
      title: 'Split & Extract',
      desc: 'Extract a page range or split every page into separate PDFs in a ZIP.',
      icon: <Scissors className="w-5 h-5 text-rose-600 dark:text-rose-400" />,
      onClick: () => setActiveToolPanel('split'),
    },
    {
      id: 'remove',
      category: 'Organize',
      title: 'Remove Pages',
      desc: 'Delete specific pages or ranges (e.g. 2, 4-5) in one step.',
      icon: <Trash2 className="w-5 h-5 text-rose-600 dark:text-rose-400" />,
      onClick: () => setActiveToolPanel('remove'),
    },
    {
      id: 'organize-grid',
      category: 'Organize',
      title: 'Organize Pages Grid',
      desc: 'Reorder, rotate, duplicate, reverse, or insert blank pages visually.',
      icon: <LayoutGrid className="w-5 h-5 text-indigo-600 dark:text-indigo-400" />,
      onClick: () => setMode('organize'),
    },
    {
      id: 'compress',
      category: 'Optimize',
      title: 'Compress PDF',
      desc: 'Reduce PDF size with Extreme, Recommended, or Light local compression.',
      icon: <Minimize2 className="w-5 h-5 text-emerald-600 dark:text-emerald-400" />,
      onClick: () => {
        setCompressResult(null);
        setActiveToolPanel('compress');
      },
    },
    {
      id: 'repair',
      category: 'Optimize',
      title: 'Repair & Rebuild PDF',
      desc: 'Reconstruct cross-reference streams and download a clean, healthy PDF.',
      icon: <Wrench className="w-5 h-5 text-teal-600 dark:text-teal-400" />,
      onClick: () => void handleUnlockRepair('Repair PDF'),
    },
    {
      id: 'watermark',
      category: 'Edit & Security',
      title: 'Add Watermark',
      desc: 'Customize text, opacity, angle, font size, and color with live preview.',
      icon: <Stamp className="w-5 h-5 text-violet-600 dark:text-violet-400" />,
      onClick: () => setActiveToolPanel('watermark'),
    },
    {
      id: 'pagenumbers',
      category: 'Edit & Security',
      title: 'Page Numbers',
      desc: 'Stamp automatic page numbering onto corners or footer center.',
      icon: <Hash className="w-5 h-5 text-sky-600 dark:text-sky-400" />,
      onClick: () => setActiveToolPanel('pagenumbers'),
    },
    {
      id: 'crop',
      category: 'Edit & Security',
      title: 'Crop Margins',
      desc: 'Trim white border margins uniformly across every page.',
      icon: <Crop className="w-5 h-5 text-amber-600 dark:text-amber-400" />,
      onClick: () => setActiveToolPanel('crop'),
    },
    {
      id: 'unlock',
      category: 'Edit & Security',
      title: 'Unlock PDF',
      desc: 'Save a restriction-free copy when editing or printing is locked.',
      icon: <Unlock className="w-5 h-5 text-emerald-600 dark:text-emerald-400" />,
      onClick: () => void handleUnlockRepair('Unlock PDF'),
    },
    {
      id: 'flatten',
      category: 'Edit & Security',
      title: 'Flatten Annotations',
      desc: 'Permanently bake highlights, drawings, stamps, and signatures into the pages.',
      icon: <ShieldCheck className="w-5 h-5 text-indigo-600 dark:text-indigo-400" />,
      onClick: () => void handleExportAnnotated(true),
    },
  ];

  return (
    <div className="flex flex-col h-full bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input ref={openInputRef} type="file" accept=".pdf" className="hidden" onChange={handleOpenPdf} />
      <input ref={mergeInputRef} type="file" accept=".pdf" multiple className="hidden" onChange={handleMergePdfs} />
      <input ref={img2PdfInputRef} type="file" accept="image/*" multiple className="hidden" onChange={handleImagesToPdf} />

      {/* Top Primary Mode & Action Header */}
      <div className="flex flex-wrap items-center justify-between gap-2 px-3 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
        <div className="flex items-center gap-2 min-w-0">
          {/* Mode Switcher */}
          <div className="flex items-center gap-0.5 p-0.5 rounded-lg bg-slate-100 dark:bg-slate-800 shrink-0">
            <button
              onClick={() => setMode('edit')}
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-md font-medium whitespace-nowrap transition-colors ${
                mode === 'edit'
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-xs'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              <Pencil className="w-3.5 h-3.5" /> Edit &amp; Sign
            </button>
            <button
              onClick={() => setMode('organize')}
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-md font-medium whitespace-nowrap transition-colors ${
                mode === 'organize'
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-xs'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              <LayoutGrid className="w-3.5 h-3.5" /> Organize Pages
            </button>
            <button
              onClick={() => setMode('tools')}
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-md font-medium whitespace-nowrap transition-colors ${
                mode === 'tools'
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-xs'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5" /> iLovePDF Tools
            </button>
          </div>

          <span className="hidden xl:inline text-slate-400 tabular-nums whitespace-nowrap">
            {pageOrder.length} page{pageOrder.length !== 1 ? 's' : ''}
            {approxFileBytes > 0 && ` · ${formatByteSize(approxFileBytes)}`}
          </span>
        </div>

        <div className="flex items-center gap-1.5 shrink-0">
          {onOpenInWord && (
            <button
              onClick={() => void handleOpenInWordReflow(false)}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-sky-600 hover:bg-sky-700 text-white font-medium whitespace-nowrap shrink-0"
              title="Convert this PDF into an editable Ultimate Word document (Microsoft Word PDF Reflow)"
            >
              <FileText className="w-3.5 h-3.5" /> Edit in Word
            </button>
          )}
          <button
            onClick={() => openInputRef.current?.click()}
            className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 font-medium whitespace-nowrap shrink-0"
          >
            <Upload className="w-3.5 h-3.5" /> Open PDF
          </button>
          <button
            onClick={() => mergeInputRef.current?.click()}
            className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 whitespace-nowrap shrink-0"
          >
            <FilePlus2 className="w-3.5 h-3.5" /> Merge
          </button>
          <button
            onClick={() => void handleExportAnnotated(false)}
            className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium whitespace-nowrap shrink-0"
          >
            <Download className="w-3.5 h-3.5" /> Export PDF
          </button>
        </div>
      </div>

      {/* Edit Mode Annotation Toolbar */}
      {mode === 'edit' && (
        <div className="flex flex-wrap items-center gap-1.5 px-3 py-1.5 bg-slate-50 dark:bg-slate-900/70 border-b border-slate-200 dark:border-slate-800 text-xs">
          <button
            onClick={() => setTool('select')}
            className={`flex items-center gap-1 px-2.5 py-1 rounded whitespace-nowrap ${tool === 'select' ? 'bg-slate-800 text-white dark:bg-slate-200 dark:text-slate-900' : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700'}`}
          >
            <MousePointer className="w-3.5 h-3.5" /> Select
          </button>
          <button
            onClick={() => setTool(tool === 'highlight' ? 'select' : 'highlight')}
            className={`flex items-center gap-1 px-2.5 py-1 rounded whitespace-nowrap ${tool === 'highlight' ? 'bg-amber-400 text-slate-900 font-medium' : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700'}`}
          >
            <Highlighter className="w-3.5 h-3.5" /> Highlight
          </button>
          <button
            onClick={() => setTool(tool === 'draw' ? 'select' : 'draw')}
            className={`flex items-center gap-1 px-2.5 py-1 rounded whitespace-nowrap ${tool === 'draw' ? 'bg-[var(--office-accent)] text-white font-medium' : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700'}`}
          >
            <Pencil className="w-3.5 h-3.5" /> Draw
          </button>
          <button
            onClick={() => setTool(tool === 'text' ? 'select' : 'text')}
            className={`flex items-center gap-1 px-2.5 py-1 rounded whitespace-nowrap ${tool === 'text' ? 'bg-[var(--office-accent)] text-white font-medium' : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700'}`}
          >
            <Type className="w-3.5 h-3.5" /> Text
          </button>
          <button
            onClick={() => setTool(tool === 'note' ? 'select' : 'note')}
            className={`flex items-center gap-1 px-2.5 py-1 rounded whitespace-nowrap ${tool === 'note' ? 'bg-[var(--office-accent)] text-white font-medium' : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700'}`}
          >
            <StickyNote className="w-3.5 h-3.5" /> Note
          </button>
          <button
            onClick={() => setSigModalOpen(true)}
            className="flex items-center gap-1 px-2.5 py-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 whitespace-nowrap"
          >
            <PenTool className="w-3.5 h-3.5" /> Sign
          </button>

          {tool === 'highlight' && (
            <div className="flex items-center gap-1 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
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
            <div className="flex items-center gap-1 px-1.5 py-0.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800">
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

          <div className="h-4 w-px bg-slate-200 dark:bg-slate-700 mx-1" />

          <button
            onClick={() => updatePdf({ rotations: { ...data.rotations, [activeOrigIdx]: ((data.rotations[activeOrigIdx] || 0) + 90) % 360 } })}
            className="flex items-center gap-1 px-2 py-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 whitespace-nowrap"
          >
            <RotateCw className="w-3.5 h-3.5" /> Rotate
          </button>
          <button
            onClick={() => setActiveToolPanel('compress')}
            className="flex items-center gap-1 px-2 py-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 whitespace-nowrap"
          >
            <Minimize2 className="w-3.5 h-3.5" /> Compress
          </button>
          <button
            onClick={() => setActiveToolPanel('watermark')}
            className="flex items-center gap-1 px-2 py-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 whitespace-nowrap"
          >
            <Stamp className="w-3.5 h-3.5" /> Watermark
          </button>
          <button
            onClick={() => setActiveToolPanel('pagenumbers')}
            className="flex items-center gap-1 px-2 py-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 whitespace-nowrap"
          >
            <Hash className="w-3.5 h-3.5" /> Numbers
          </button>

          {/* Zoom + Inspector Controls */}
          <div className="flex items-center gap-1 ml-auto">
            <button
              onClick={() => setZoom((z) => Math.max(0.5, Math.round((z - 0.15) * 100) / 100))}
              className="p-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700"
              title="Zoom Out"
            >
              <ZoomOut className="w-3.5 h-3.5" />
            </button>
            <span className="px-1.5 font-mono-tabular text-[11px] font-medium min-w-[40px] text-center">
              {Math.round(zoom * 100)}%
            </span>
            <button
              onClick={() => setZoom((z) => Math.min(2.4, Math.round((z + 0.15) * 100) / 100))}
              className="p-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700"
              title="Zoom In"
            >
              <ZoomIn className="w-3.5 h-3.5" />
            </button>
            <button
              onClick={() => void handleFitWidth()}
              className="flex items-center gap-1 px-2 py-1 rounded bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 whitespace-nowrap"
              title="Fit Page Width"
            >
              <Maximize2 className="w-3.5 h-3.5" /> Fit
            </button>
            <button
              onClick={() => setShowInspector((v) => !v)}
              className={`p-1 rounded ${showInspector ? 'bg-slate-800 text-white dark:bg-slate-200 dark:text-slate-900' : 'bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700'}`}
              title="Toggle Properties Panel"
            >
              <PanelRight className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Progress / Status Strip */}
      {busyLabel && (
        <div className="px-4 py-1.5 text-xs bg-sky-50 dark:bg-sky-950/60 text-sky-700 dark:text-sky-300 border-b border-slate-200 dark:border-slate-800 flex items-center gap-3">
          <span className="font-medium">{busyLabel}</span>
          {busyPct > 0 && (
            <div className="w-40 h-1.5 bg-sky-200 dark:bg-sky-900 rounded-full overflow-hidden">
              <div className="h-full bg-sky-600 transition-all" style={{ width: `${busyPct}%` }} />
            </div>
          )}
          {busyPct > 0 && <span className="tabular-nums font-mono-tabular">{busyPct}%</span>}
        </div>
      )}
      {statusMsg && !busyLabel && (
        <div className="px-4 py-1 text-xs bg-sky-50 dark:bg-sky-950/40 text-sky-700 dark:text-sky-300 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <span className="truncate">{statusMsg}</span>
          <button onClick={() => setStatusMsg(null)} className="text-[11px] underline ml-4 shrink-0">Dismiss</button>
        </div>
      )}

      {/* MODE 1: EDIT & SIGN */}
      {mode === 'edit' && (
        <div className="flex flex-1 min-h-0 overflow-hidden">
          {/* Left Thumbnail Page Organizer */}
          <aside className="w-44 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-2.5 overflow-y-auto space-y-2.5 shrink-0">
            <div className="flex items-center justify-between text-[11px] font-semibold text-slate-500 uppercase tracking-wider px-1">
              <span className="flex items-center gap-1"><Layers className="w-3.5 h-3.5" /> Pages ({pageOrder.length})</span>
              <button
                onClick={() => void handleInsertBlankPage(activeOrigIdx)}
                title="Insert blank page"
                className="p-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
              >
                <Plus className="w-3.5 h-3.5" />
              </button>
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
            <div ref={viewportScrollRef} className="flex-1 overflow-auto p-6 flex flex-col items-center">
              <div
                ref={pageSurfaceRef}
                onMouseDown={handleSurfaceMouseDown}
                style={{ width: pageSize.width, height: pageSize.height }}
                className={`relative bg-white shadow-xl border border-slate-300 dark:border-slate-700 shrink-0 select-none ${
                  tool === 'select' ? 'cursor-default' : 'cursor-crosshair'
                }`}
              >
                <canvas
                  ref={mainCanvasRef}
                  style={{ width: pageSize.width, height: pageSize.height }}
                  className="block pointer-events-none"
                />

                {/* Live Watermark Overlay */}
                {wmOptions.text && (
                  <div className="pointer-events-none absolute inset-0 flex items-center justify-center overflow-hidden">
                    <span
                      style={{
                        color: wmOptions.color,
                        opacity: wmOptions.opacity,
                        fontSize: `${wmOptions.fontSize * zoom}px`,
                        transform: `rotate(${-wmOptions.angle}deg)`,
                      }}
                      className="font-bold uppercase tracking-widest whitespace-nowrap"
                    >
                      {wmOptions.text}
                    </span>
                  </div>
                )}

                {/* Live Page Number Preview */}
                {pageNumbers.enabled && (
                  <div
                    style={{ fontSize: `${Math.max(9, pageNumbers.fontSize * zoom)}px` }}
                    className={`pointer-events-none absolute text-slate-600 font-medium tabular-nums ${
                      pageNumbers.position === 'bottom-left'
                        ? 'bottom-3 left-6'
                        : pageNumbers.position === 'bottom-right'
                        ? 'bottom-3 right-6'
                        : pageNumbers.position === 'top-right'
                        ? 'top-3 right-6'
                        : 'bottom-3 left-1/2 -translate-x-1/2'
                    }`}
                  >
                    {pageNumLabel}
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
                          <img src={ann.dataUrl} alt="Signature" className="h-14 w-auto object-contain pointer-events-none" />
                        )}
                      </div>
                    );
                  })}
              </div>
            </div>

            {/* Bottom Page Navigation Bar */}
            <div className="flex items-center justify-between px-4 py-1.5 bg-white dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 text-xs">
              <span className="text-slate-500 truncate">
                {tool === 'select'
                  ? 'Need full text editing? Click "Edit in Word" above to reflow paragraphs & tables like Microsoft Word.'
                  : tool === 'highlight'
                  ? 'Drag across text on the PDF page to highlight.'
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

          {/* Right Inspector Panel */}
          {showInspector && (
            <aside className="w-72 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3.5 overflow-y-auto shrink-0 space-y-5 text-xs">
              <div>
                <h4 className="font-semibold text-slate-500 uppercase tracking-wider mb-2">Annotation Properties</h4>
                {!selectedAnn ? (
                  <p className="text-slate-400 leading-relaxed">
                    Select a tool above to annotate directly on the page, or click an existing mark to customize or delete it.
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

              <div className="pt-3 border-t border-slate-200 dark:border-slate-800 space-y-2.5">
                <h4 className="font-semibold text-slate-500 uppercase tracking-wider">Quick Actions</h4>
                <label className="block">
                  <span className="text-[11px] text-slate-500">Default Stamp / Note Text</span>
                  <input
                    value={stampText}
                    onChange={(e) => setStampText(e.target.value)}
                    placeholder="APPROVED"
                    className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                </label>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    onClick={() => setActiveToolPanel('split')}
                    className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 text-left flex items-center gap-1.5"
                  >
                    <Scissors className="w-3.5 h-3.5 text-rose-500" /> Split PDF
                  </button>
                  <button
                    onClick={() => setActiveToolPanel('pdf2img')}
                    className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 text-left flex items-center gap-1.5"
                  >
                    <FileImage className="w-3.5 h-3.5 text-amber-500" /> To JPG/PNG
                  </button>
                  <button
                    onClick={() => setActiveToolPanel('img2pdf')}
                    className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 text-left flex items-center gap-1.5"
                  >
                    <ImagePlus className="w-3.5 h-3.5 text-emerald-500" /> Img to PDF
                  </button>
                  <button
                    onClick={() => setActiveToolPanel('remove')}
                    className="px-2 py-1.5 rounded border border-slate-200 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 text-left flex items-center gap-1.5"
                  >
                    <Trash2 className="w-3.5 h-3.5 text-rose-500" /> Del Pages
                  </button>
                </div>
              </div>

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
      )}

      {/* MODE 2: ORGANIZE PAGES GRID */}
      {mode === 'organize' && (
        <div className="flex-1 overflow-auto p-6 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg px-4 py-3 text-xs">
            <div className="flex flex-wrap items-center gap-2">
              <button
                onClick={() => void handleInsertBlankPage(pageOrder.length - 1)}
                className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
              >
                <Plus className="w-3.5 h-3.5" /> Add Blank Page
              </button>
              <button
                onClick={() => handleRotateAllPages(90)}
                className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700"
              >
                <RotateCw className="w-3.5 h-3.5" /> Rotate All 90° CW
              </button>
              <button
                onClick={() => handleRotateAllPages(-90)}
                className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700"
              >
                <RotateCcw className="w-3.5 h-3.5" /> Rotate All 90° CCW
              </button>
              <button
                onClick={() => setPageOrder((p) => [...p].reverse())}
                className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700"
              >
                Reverse Order
              </button>
              <button
                onClick={() => setActiveToolPanel('remove')}
                className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/30"
              >
                Remove Range
              </button>
            </div>
            <button
              onClick={() => void handleExportAnnotated(false)}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 font-medium"
            >
              <Download className="w-3.5 h-3.5" /> Save Reorganized PDF
            </button>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5 xl:grid-cols-6 gap-4">
            {pageOrder.map((origIdx, orderPos) => (
              <div
                key={`org-${origIdx}-${orderPos}`}
                className="rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-2.5 flex flex-col gap-2"
              >
                <div
                  onClick={() => {
                    setActivePage(orderPos);
                    setMode('edit');
                  }}
                  className="cursor-pointer"
                  title="Click to edit page"
                >
                  <PdfThumbnail pdfProxy={pdfProxy} pageNumber1={origIdx + 1} rotation={data.rotations[origIdx] || 0} scale={0.35} />
                </div>
                <div className="flex items-center justify-between text-xs">
                  <span className="font-semibold tabular-nums">Page {orderPos + 1}</span>
                  <span className="text-[11px] text-slate-400 tabular-nums">
                    {data.rotations[origIdx] ? `${data.rotations[origIdx]}°` : ''}
                  </span>
                </div>
                <div className="flex items-center justify-between gap-1 pt-1 border-t border-slate-100 dark:border-slate-800">
                  <div className="flex items-center gap-0.5">
                    <button
                      disabled={orderPos === 0}
                      onClick={() => {
                        const next = [...pageOrder];
                        [next[orderPos - 1], next[orderPos]] = [next[orderPos], next[orderPos - 1]];
                        setPageOrder(next);
                      }}
                      className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-30"
                      title="Move earlier"
                    >
                      <ArrowLeft className="w-3.5 h-3.5" />
                    </button>
                    <button
                      disabled={orderPos >= pageOrder.length - 1}
                      onClick={() => {
                        const next = [...pageOrder];
                        [next[orderPos + 1], next[orderPos]] = [next[orderPos], next[orderPos + 1]];
                        setPageOrder(next);
                      }}
                      className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-30"
                      title="Move later"
                    >
                      <ArrowRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                  <div className="flex items-center gap-0.5">
                    <button
                      onClick={() =>
                        updatePdf({ rotations: { ...data.rotations, [origIdx]: ((data.rotations[origIdx] || 0) + 90) % 360 } })
                      }
                      className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                      title="Rotate 90°"
                    >
                      <RotateCw className="w-3.5 h-3.5" />
                    </button>
                    <button
                      onClick={() => void handleDuplicatePage(origIdx)}
                      className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800"
                      title="Duplicate page"
                    >
                      <Copy className="w-3.5 h-3.5" />
                    </button>
                    {pageOrder.length > 1 && (
                      <button
                        onClick={() => setPageOrder(pageOrder.filter((_, idx) => idx !== orderPos))}
                        className="p-1 rounded hover:bg-rose-50 dark:hover:bg-rose-950/30 text-slate-400 hover:text-rose-600"
                        title="Remove page"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* MODE 3: iLovePDF ALL-IN-ONE OFFLINE TOOLKIT */}
      {mode === 'tools' && (
        <div className="flex-1 overflow-auto p-6">
          <div className="max-w-6xl mx-auto space-y-6">
            <div className="flex flex-wrap items-end justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
              <div>
                <h2 className="text-xl font-bold tracking-tight">iLovePDF Offline Toolkit</h2>
                <p className="text-xs text-slate-500 mt-1">
                  Every conversion, split, merge, compression, watermark, and Word reflow runs 100% locally in your browser — zero uploads.
                </p>
              </div>
              <span className="text-xs text-slate-500 tabular-nums">
                Active PDF: <strong className="text-slate-800 dark:text-slate-200">{data.fileName}</strong> · {data.pageCount} pages
                {approxFileBytes > 0 && ` · ${formatByteSize(approxFileBytes)}`}
              </span>
            </div>

            {(['Convert', 'Organize', 'Optimize', 'Edit & Security'] as const).map((cat) => (
              <section key={cat} className="space-y-3">
                <h3 className="text-xs font-semibold uppercase tracking-wider text-slate-500">{cat}</h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5">
                  {toolCards
                    .filter((c) => c.category === cat)
                    .map((card) => (
                      <button
                        key={card.id}
                        onClick={card.onClick}
                        className="text-left p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 hover:border-[var(--office-accent)] hover:shadow-xs transition-all flex flex-col gap-2"
                      >
                        <div className="w-9 h-9 rounded-md bg-slate-100 dark:bg-slate-800 flex items-center justify-center">
                          {card.icon}
                        </div>
                        <div className="font-semibold text-sm text-slate-900 dark:text-slate-100">{card.title}</div>
                        <p className="text-xs text-slate-500 leading-relaxed">{card.desc}</p>
                      </button>
                    ))}
                </div>
              </section>
            ))}
          </div>
        </div>
      )}

      {/* TOOL DIALOGS (Split, Compress, Remove, PDF↔Images, Watermark, Page Numbers, Crop, PDF→Word) */}
      {activeToolPanel && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4">
          <div className="bg-white dark:bg-slate-900 rounded-lg border border-slate-200 dark:border-slate-800 p-5 w-full max-w-md space-y-4 text-xs shadow-xl">
            <div className="flex items-center justify-between">
              <h4 className="text-sm font-semibold">
                {activeToolPanel === 'pdf2word' && 'Open PDF in Ultimate Word (Reflow)'}
                {activeToolPanel === 'split' && 'Split & Extract PDF'}
                {activeToolPanel === 'compress' && 'Compress PDF'}
                {activeToolPanel === 'remove' && 'Remove Pages'}
                {activeToolPanel === 'pdf2img' && 'Convert PDF to Images'}
                {activeToolPanel === 'img2pdf' && 'Convert Images (JPG / PNG) to PDF'}
                {activeToolPanel === 'watermark' && 'Configure Watermark'}
                {activeToolPanel === 'pagenumbers' && 'Configure Page Numbers'}
                {activeToolPanel === 'crop' && 'Crop PDF Margins'}
              </h4>
              <button onClick={() => setActiveToolPanel(null)} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800">
                <X className="w-4 h-4" />
              </button>
            </div>

            {activeToolPanel === 'pdf2word' && (
              <div className="space-y-3">
                <p className="text-slate-500 leading-relaxed">
                  Just like Microsoft Word&apos;s PDF Reflow, this converts headings, paragraphs, bold/italic formatting, lists, and multi-column tables into a fully editable Word document.
                </p>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input type="checkbox" checked={reflowIncludeBreaks} onChange={(e) => setReflowIncludeBreaks(e.target.checked)} />
                  <span>Keep page break dividers between PDF pages</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input type="checkbox" checked={reflowAsImages} onChange={(e) => setReflowAsImages(e.target.checked)} />
                  <span>Insert pages as layout snapshots (best for scanned/graphic PDFs)</span>
                </label>
                <div className="flex flex-col gap-2 pt-2">
                  {onOpenInWord && (
                    <button
                      onClick={() => void handleOpenInWordReflow(false)}
                      className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium flex items-center justify-center gap-1.5"
                    >
                      <FileText className="w-4 h-4" /> Open &amp; Edit in Ultimate Word
                    </button>
                  )}
                  <button
                    onClick={() => void handleOpenInWordReflow(true)}
                    className="w-full py-2 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 font-medium flex items-center justify-center gap-1.5"
                  >
                    <Download className="w-4 h-4" /> Download as .docx File
                  </button>
                </div>
              </div>
            )}

            {activeToolPanel === 'split' && (
              <div className="space-y-3">
                <p className="text-slate-500">Extract a specific range of pages or export every page into its own PDF file.</p>
                <div className="flex items-center gap-2">
                  <label className="flex-1">
                    <span className="text-[11px] text-slate-500">From Page</span>
                    <input type="number" min={1} max={data.pageCount} value={splitStart} onChange={(e) => setSplitStart(Number(e.target.value))} className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
                  </label>
                  <label className="flex-1">
                    <span className="text-[11px] text-slate-500">To Page</span>
                    <input type="number" min={1} max={data.pageCount} value={splitEnd} onChange={(e) => setSplitEnd(Number(e.target.value))} className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
                  </label>
                </div>
                <button onClick={() => void handleSplitDownload()} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Extract Range ({splitStart}–{splitEnd}) as PDF
                </button>
                <button onClick={() => void handleSplitAllZip()} className="w-full py-2 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 font-medium flex items-center justify-center gap-1.5">
                  <FileArchive className="w-4 h-4" /> Split All {data.pageCount} Pages into ZIP
                </button>
              </div>
            )}

            {activeToolPanel === 'compress' && (
              <div className="space-y-3">
                <p className="text-slate-500">
                  Current size: <strong className="tabular-nums text-slate-900 dark:text-white">{formatByteSize(approxFileBytes)}</strong>. Choose compression strength (note: rasterizes pages locally to shrink embedded graphics/scans):
                </p>
                {([
                  { id: 'extreme', label: 'Extreme Compression', sub: 'Smallest file size, lower DPI' },
                  { id: 'recommended', label: 'Recommended Compression', sub: 'Balanced crispness & size' },
                  { id: 'less', label: 'Less Compression', sub: 'High quality, moderate reduction' },
                ] as const).map((opt) => (
                  <button
                    key={opt.id}
                    onClick={() => setCompressLevel(opt.id)}
                    className={`w-full text-left p-2.5 rounded border ${
                      compressLevel === opt.id
                        ? 'border-[var(--office-accent)] bg-sky-50/70 dark:bg-sky-950/40'
                        : 'border-slate-200 dark:border-slate-700'
                    }`}
                  >
                    <div className="font-semibold">{opt.label}</div>
                    <div className="text-slate-500">{opt.sub}</div>
                  </button>
                ))}
                {compressResult && (
                  <div className="p-2.5 rounded bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800 text-emerald-800 dark:text-emerald-200 space-y-2">
                    <div className="font-medium tabular-nums">
                      {formatByteSize(compressResult.before)} → {formatByteSize(compressResult.after)}
                    </div>
                    <div className="flex gap-2">
                      <button
                        onClick={() => downloadBlob(new Blob([new Uint8Array(compressResult.bytes)], { type: 'application/pdf' }), `${doc.title}_compressed.pdf`)}
                        className="flex-1 py-1.5 rounded bg-emerald-600 text-white font-medium"
                      >
                        Download Compressed
                      </button>
                      <button
                        onClick={() => {
                          updatePdf({ base64Pdf: uint8ToBase64(compressResult.bytes) });
                          setActiveToolPanel(null);
                        }}
                        className="flex-1 py-1.5 rounded bg-white dark:bg-slate-800 border border-emerald-300 dark:border-emerald-700 font-medium"
                      >
                        Replace Active PDF
                      </button>
                    </div>
                  </div>
                )}
                <button onClick={() => void handleCompressPdf()} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Compress PDF Now
                </button>
              </div>
            )}

            {activeToolPanel === 'remove' && (
              <div className="space-y-3">
                <p className="text-slate-500">Enter page numbers or ranges to delete (out of {data.pageCount} pages), e.g. <code>2, 4-5</code>:</p>
                <input
                  value={removeExpr}
                  onChange={(e) => setRemoveExpr(e.target.value)}
                  placeholder="e.g. 2, 4-6"
                  className="w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 font-mono-tabular"
                />
                <button onClick={() => void handleRemovePages()} className="w-full py-2 rounded bg-rose-600 hover:bg-rose-700 text-white font-medium">
                  Remove Specified Pages
                </button>
              </div>
            )}

            {activeToolPanel === 'pdf2img' && (
              <div className="space-y-3">
                <p className="text-slate-500">Choose output image format for all {data.pageCount} page(s):</p>
                <div className="flex gap-2">
                  {(['png', 'jpeg'] as const).map((fmt) => (
                    <button
                      key={fmt}
                      onClick={() => setImgExportFormat(fmt)}
                      className={`flex-1 py-2 rounded border font-medium uppercase ${
                        imgExportFormat === fmt ? 'border-[var(--office-accent)] bg-sky-50 dark:bg-sky-950/40' : 'border-slate-200 dark:border-slate-700'
                      }`}
                    >
                      {fmt}
                    </button>
                  ))}
                </div>
                <button onClick={() => void handlePdfToImages()} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Export {data.pageCount > 1 ? `ZIP (${data.pageCount} ${imgExportFormat.toUpperCase()}s)` : imgExportFormat.toUpperCase()}
                </button>
              </div>
            )}

            {activeToolPanel === 'img2pdf' && (
              <div className="space-y-3">
                <p className="text-slate-500">Select JPG, PNG, or WebP images to build a multi-page PDF locally:</p>
                <select
                  value={img2PdfMode}
                  onChange={(e) => setImg2PdfMode(e.target.value as typeof img2PdfMode)}
                  className="w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                >
                  <option value="a4-portrait">A4 Portrait (Fitted)</option>
                  <option value="a4-landscape">A4 Landscape (Fitted)</option>
                  <option value="fit">Fit Page to Image Size</option>
                </select>
                <button onClick={() => img2PdfInputRef.current?.click()} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Select Images &amp; Create PDF
                </button>
              </div>
            )}

            {activeToolPanel === 'watermark' && (
              <div className="space-y-3">
                <label className="block">
                  <span className="text-[11px] text-slate-500">Watermark Text</span>
                  <input
                    value={wmOptions.text}
                    onChange={(e) => updatePdf({ watermarkText: e.target.value, watermarkOptions: { ...wmOptions, text: e.target.value } })}
                    placeholder="CONFIDENTIAL"
                    className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  />
                </label>
                <label className="block">
                  <span className="text-[11px] text-slate-500">Opacity: {Math.round(wmOptions.opacity * 100)}%</span>
                  <input
                    type="range"
                    min={0.05}
                    max={0.65}
                    step={0.05}
                    value={wmOptions.opacity}
                    onChange={(e) => updatePdf({ watermarkOptions: { ...wmOptions, opacity: Number(e.target.value) } })}
                    className="w-full"
                  />
                </label>
                <div className="grid grid-cols-2 gap-2">
                  <label>
                    <span className="text-[11px] text-slate-500">Font Size</span>
                    <input
                      type="number"
                      min={18}
                      max={96}
                      value={wmOptions.fontSize}
                      onChange={(e) => updatePdf({ watermarkOptions: { ...wmOptions, fontSize: Number(e.target.value) } })}
                      className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                    />
                  </label>
                  <label>
                    <span className="text-[11px] text-slate-500">Angle (°)</span>
                    <input
                      type="number"
                      min={-90}
                      max={90}
                      value={wmOptions.angle}
                      onChange={(e) => updatePdf({ watermarkOptions: { ...wmOptions, angle: Number(e.target.value) } })}
                      className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                    />
                  </label>
                </div>
                <div className="flex items-center justify-between">
                  <span>Watermark Color</span>
                  <input
                    type="color"
                    value={wmOptions.color}
                    onChange={(e) => updatePdf({ watermarkOptions: { ...wmOptions, color: e.target.value } })}
                  />
                </div>
                <button onClick={() => setActiveToolPanel(null)} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Done (Preview Live on Page)
                </button>
              </div>
            )}

            {activeToolPanel === 'pagenumbers' && (
              <div className="space-y-3">
                <label className="flex items-center gap-2 cursor-pointer font-medium">
                  <input
                    type="checkbox"
                    checked={pageNumbers.enabled}
                    onChange={(e) => updatePdf({ pageNumbers: { ...pageNumbers, enabled: e.target.checked } })}
                  />
                  <span>Enable Automatic Page Numbers</span>
                </label>
                <label className="block">
                  <span className="text-[11px] text-slate-500">Position</span>
                  <select
                    value={pageNumbers.position}
                    onChange={(e) => updatePdf({ pageNumbers: { ...pageNumbers, position: e.target.value as PdfPageNumberOptions['position'] } })}
                    className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    <option value="bottom-center">Bottom Center</option>
                    <option value="bottom-right">Bottom Right</option>
                    <option value="bottom-left">Bottom Left</option>
                    <option value="top-right">Top Right</option>
                  </select>
                </label>
                <label className="block">
                  <span className="text-[11px] text-slate-500">Format</span>
                  <select
                    value={pageNumbers.format}
                    onChange={(e) => updatePdf({ pageNumbers: { ...pageNumbers, format: e.target.value as PdfPageNumberOptions['format'] } })}
                    className="mt-0.5 w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                  >
                    <option value="x-of-n">1 / {pageOrder.length}</option>
                    <option value="page-x">Page 1</option>
                    <option value="number">1</option>
                  </select>
                </label>
                <div className="grid grid-cols-2 gap-2">
                  <label>
                    <span className="text-[11px] text-slate-500">Start At</span>
                    <input
                      type="number"
                      min={1}
                      value={pageNumbers.startNumber}
                      onChange={(e) => updatePdf({ pageNumbers: { ...pageNumbers, startNumber: Math.max(1, Number(e.target.value)) } })}
                      className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                    />
                  </label>
                  <label>
                    <span className="text-[11px] text-slate-500">Font Size</span>
                    <input
                      type="number"
                      min={7}
                      max={20}
                      value={pageNumbers.fontSize}
                      onChange={(e) => updatePdf({ pageNumbers: { ...pageNumbers, fontSize: Math.max(7, Number(e.target.value)) } })}
                      className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums"
                    />
                  </label>
                </div>
                <button onClick={() => setActiveToolPanel(null)} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Done
                </button>
              </div>
            )}

            {activeToolPanel === 'crop' && (
              <div className="space-y-3">
                <p className="text-slate-500">Trim uniform border margins (points) off every page:</p>
                <label className="block">
                  <span className="text-[11px] text-slate-500">Trim Margin: {cropMarginPt} pt</span>
                  <input type="range" min={8} max={96} value={cropMarginPt} onChange={(e) => setCropMarginPt(Number(e.target.value))} className="w-full" />
                </label>
                <button onClick={() => void handleCropMargins()} className="w-full py-2 rounded bg-[var(--office-accent)] text-white font-medium">
                  Crop All Pages
                </button>
              </div>
            )}
          </div>
        </div>
      )}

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
