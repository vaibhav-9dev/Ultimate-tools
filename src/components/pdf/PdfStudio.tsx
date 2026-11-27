import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  Download,
  FilePlus2,
  Highlighter,
  Layers,
  PenTool,
  RotateCw,
  Scissors,
  StickyNote,
  Trash2,
  Type,
  Upload,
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

interface PdfStudioProps {
  doc: OfficeDocument;
  onChange: (updated: OfficeDocument) => void;
}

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
  const [blobUrl, setBlobUrl] = useState<string | null>(null);
  const [tool, setTool] = useState<'select' | 'highlight' | 'note' | 'text' | 'signature'>('select');
  const [stampText, setStampText] = useState('APPROVED');
  const [splitStart, setSplitStart] = useState(1);
  const [splitEnd, setSplitEnd] = useState(Math.max(1, data.pageCount));
  const [sigModalOpen, setSigModalOpen] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  const openInputRef = useRef<HTMLInputElement>(null);
  const mergeInputRef = useRef<HTMLInputElement>(null);
  const sigCanvasRef = useRef<HTMLCanvasElement>(null);
  const drawingRef = useRef(false);

  useEffect(() => {
    setPageOrder(Array.from({ length: data.pageCount }, (_, i) => i));
    setSplitEnd(Math.max(1, data.pageCount));
  }, [data.pageCount, doc.id]);

  useEffect(() => {
    let activeUrl: string | null = null;
    (async () => {
      if (!data.base64Pdf) {
        const blank = await createBlankPdf(doc.title, data.pageCount);
        onChange({ ...doc, pdfData: { ...blank, annotations: data.annotations, watermarkText: data.watermarkText } });
        return;
      }
      const bytes = base64ToUint8(data.base64Pdf);
      activeUrl = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }));
      setBlobUrl(activeUrl);
    })();
    return () => {
      if (activeUrl) URL.revokeObjectURL(activeUrl);
    };
  }, [data.base64Pdf]);

  const updatePdf = (patch: Partial<PdfDocData>) => {
    onChange({ ...doc, updatedAt: Date.now(), pdfData: { ...data, ...patch } });
  };

  const handleOpenPdf = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const loaded = await loadPdfFromFile(file);
      onChange({ ...doc, title: file.name.replace(/\.pdf$/i, ''), updatedAt: Date.now(), pdfData: loaded });
      setActivePage(0);
      setStatusMsg(`Loaded ${file.name} (${loaded.pageCount} pages)`);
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
    setStatusMsg('Exported annotated PDF.');
  };

  const addAnnotationAt = (xPct: number, yPct: number, sigDataUrl?: string) => {
    if (tool === 'select' && !sigDataUrl) return;
    const ann: PdfAnnotation = {
      id: `ann-${Date.now()}`,
      pageIndex: activePage,
      type: sigDataUrl ? 'signature' : tool === 'select' ? 'text' : tool,
      x: xPct,
      y: yPct,
      width: tool === 'highlight' ? 28 : undefined,
      text: tool === 'text' || tool === 'note' ? stampText : undefined,
      dataUrl: sigDataUrl,
    };
    updatePdf({ annotations: [...data.annotations, ann] });
    setTool('select');
  };

  return (
    <div className="flex flex-col h-full bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input ref={openInputRef} type="file" accept=".pdf" className="hidden" onChange={handleOpenPdf} />
      <input ref={mergeInputRef} type="file" accept=".pdf" multiple className="hidden" onChange={handleMergePdfs} />

      {/* Toolbar */}
      <div className="flex flex-wrap items-center gap-2 px-3 py-2 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 text-xs">
        <button onClick={() => openInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 font-medium whitespace-nowrap">
          <Upload className="w-3.5 h-3.5" /> Open PDF
        </button>
        <button onClick={() => mergeInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
          <FilePlus2 className="w-3.5 h-3.5" /> Merge PDFs
        </button>
        <button onClick={handleExportAnnotated} className="flex items-center gap-1.5 px-2.5 py-1.5 rounded bg-[var(--office-accent)] text-white font-medium whitespace-nowrap">
          <Download className="w-3.5 h-3.5" /> Export Edited PDF
        </button>

        <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />

        <button onClick={() => setTool(tool === 'highlight' ? 'select' : 'highlight')} className={`flex items-center gap-1 px-2.5 py-1.5 rounded ${tool === 'highlight' ? 'bg-amber-400 text-slate-900' : 'bg-slate-100 dark:bg-slate-800'}`}>
          <Highlighter className="w-3.5 h-3.5" /> Highlight
        </button>
        <button onClick={() => setTool(tool === 'note' ? 'select' : 'note')} className={`flex items-center gap-1 px-2.5 py-1.5 rounded ${tool === 'note' ? 'bg-[var(--office-accent)] text-white' : 'bg-slate-100 dark:bg-slate-800'}`}>
          <StickyNote className="w-3.5 h-3.5" /> Sticky Note
        </button>
        <button onClick={() => setTool(tool === 'text' ? 'select' : 'text')} className={`flex items-center gap-1 px-2.5 py-1.5 rounded ${tool === 'text' ? 'bg-[var(--office-accent)] text-white' : 'bg-slate-100 dark:bg-slate-800'}`}>
          <Type className="w-3.5 h-3.5" /> Text Stamp
        </button>
        <input value={stampText} onChange={(e) => setStampText(e.target.value)} placeholder="Stamp text..." className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-28" />
        <button onClick={() => setSigModalOpen(true)} className="flex items-center gap-1 px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
          <PenTool className="w-3.5 h-3.5" /> Sign
        </button>

        <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />

        <button
          onClick={() => updatePdf({ rotations: { ...data.rotations, [activePage]: ((data.rotations[activePage] || 0) + 90) % 360 } })}
          className="flex items-center gap-1 px-2 py-1.5 rounded bg-slate-100 dark:bg-slate-800"
        >
          <RotateCw className="w-3.5 h-3.5" /> Rotate
        </button>
        <input
          value={data.watermarkText || ''}
          onChange={(e) => updatePdf({ watermarkText: e.target.value })}
          placeholder="Watermark..."
          className="px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 w-28"
        />

        <div className="flex items-center gap-1 ml-auto">
          <Scissors className="w-3.5 h-3.5 text-slate-400" />
          <input type="number" min={1} max={data.pageCount} value={splitStart} onChange={(e) => setSplitStart(Number(e.target.value))} className="w-11 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
          <span>–</span>
          <input type="number" min={1} max={data.pageCount} value={splitEnd} onChange={(e) => setSplitEnd(Number(e.target.value))} className="w-11 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
          <button onClick={handleSplitDownload} className="px-2 py-1 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200">Split</button>
        </div>
      </div>

      {statusMsg && (
        <div className="px-4 py-1 text-xs bg-sky-50 dark:bg-sky-950/40 text-sky-700 dark:text-sky-300 border-b border-slate-200 dark:border-slate-800">
          {statusMsg}
        </div>
      )}

      <div className="flex flex-1 min-h-0 overflow-hidden">
        {/* Page Organizer Rail */}
        <aside className="w-52 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 overflow-y-auto space-y-2 shrink-0">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span className="flex items-center gap-1"><Layers className="w-3.5 h-3.5" /> Pages ({pageOrder.length})</span>
          </div>
          {pageOrder.map((origIdx, orderPos) => (
            <div
              key={`${origIdx}-${orderPos}`}
              onClick={() => setActivePage(orderPos)}
              className={`p-2 rounded border text-xs cursor-pointer flex items-center justify-between ${
                activePage === orderPos
                  ? 'border-[var(--office-accent)] bg-sky-50/60 dark:bg-sky-950/30 font-medium'
                  : 'border-slate-200 dark:border-slate-800'
              }`}
            >
              <span className="tabular-nums">Page {origIdx + 1}</span>
              <div className="flex items-center gap-0.5">
                {orderPos > 0 && (
                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      const next = [...pageOrder];
                      [next[orderPos - 1], next[orderPos]] = [next[orderPos], next[orderPos - 1]];
                      setPageOrder(next);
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
                      setActivePage(0);
                    }}
                    className="p-0.5 text-slate-400 hover:text-rose-600"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                )}
              </div>
            </div>
          ))}
        </aside>

        {/* Interactive Annotation Overlay + Live PDF Preview */}
        <div className="flex-1 flex flex-col lg:flex-row overflow-hidden p-4 gap-4">
          <div className="flex-1 flex flex-col items-center overflow-auto">
            <div className="text-xs text-slate-500 mb-2">
              {tool === 'select'
                ? `Annotation Canvas — Page ${activePage + 1} (Choose Highlight, Note, Text, or Sign above, then click anywhere on the page)`
                : `Click anywhere on Page ${activePage + 1} to place ${tool}`}
            </div>
            <div
              onClick={(e) => {
                const rect = e.currentTarget.getBoundingClientRect();
                const xPct = Math.round(((e.clientX - rect.left) / rect.width) * 100);
                const yPct = Math.round(((e.clientY - rect.top) / rect.height) * 100);
                addAnnotationAt(xPct, yPct);
              }}
              style={{ transform: `rotate(${data.rotations[activePage] || 0}deg)` }}
              className="relative w-[540px] h-[720px] bg-white text-slate-900 shadow-md border border-slate-300 shrink-0 cursor-crosshair overflow-hidden"
            >
              <div className="p-8 text-xs text-slate-400 border-b border-slate-100 flex justify-between">
                <span>{data.fileName}</span>
                <span className="tabular-nums">Page {activePage + 1} of {pageOrder.length}</span>
              </div>

              {data.watermarkText && (
                <div className="pointer-events-none absolute inset-0 flex items-center justify-center">
                  <span className="text-5xl font-bold text-slate-200 -rotate-35 uppercase">{data.watermarkText}</span>
                </div>
              )}

              {data.annotations
                .filter((a) => a.pageIndex === activePage)
                .map((ann) => (
                  <div
                    key={ann.id}
                    style={{ left: `${ann.x}%`, top: `${ann.y}%` }}
                    className="absolute z-10 group"
                  >
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        updatePdf({ annotations: data.annotations.filter((x) => x.id !== ann.id) });
                      }}
                      title="Remove annotation"
                      className="hidden group-hover:flex absolute -top-2.5 -right-2.5 w-4 h-4 rounded-full bg-rose-600 text-white text-[10px] items-center justify-center shadow"
                    >
                      ×
                    </button>
                    {ann.type === 'highlight' && (
                      <div className="w-36 h-5 bg-yellow-300/60 border border-yellow-500/40 rounded-sm" />
                    )}
                    {(ann.type === 'note' || ann.type === 'text') && (
                      <div className={`px-2 py-1 rounded text-xs font-semibold shadow-sm ${ann.type === 'note' ? 'bg-amber-100 text-amber-900 border border-amber-300' : 'text-sky-800 bg-sky-50/90 border border-sky-200'}`}>
                        {ann.text}
                      </div>
                    )}
                    {ann.type === 'signature' && ann.dataUrl && (
                      <img src={ann.dataUrl} alt="Signature" className="h-12 object-contain" />
                    )}
                  </div>
                ))}
            </div>
          </div>

          {blobUrl && (
            <div className="w-full lg:w-[440px] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden bg-white dark:bg-slate-900 flex flex-col shrink-0">
              <div className="px-3 py-1.5 text-xs font-medium border-b border-slate-200 dark:border-slate-800 text-slate-500">
                Rendered PDF Document Preview
              </div>
              <iframe src={blobUrl} title="PDF Preview" className="flex-1 w-full bg-white" />
            </div>
          )}
        </div>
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
                drawingRef.current = true;
                const ctx = sigCanvasRef.current?.getContext('2d');
                const rect = e.currentTarget.getBoundingClientRect();
                ctx?.beginPath();
                ctx?.moveTo(e.clientX - rect.left, e.clientY - rect.top);
              }}
              onMouseMove={(e) => {
                if (!drawingRef.current) return;
                const ctx = sigCanvasRef.current?.getContext('2d');
                const rect = e.currentTarget.getBoundingClientRect();
                if (ctx) {
                  ctx.lineWidth = 2.5;
                  ctx.strokeStyle = '#0f172a';
                  ctx.lineTo(e.clientX - rect.left, e.clientY - rect.top);
                  ctx.stroke();
                }
              }}
              onMouseUp={() => (drawingRef.current = false)}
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
              <button onClick={() => setSigModalOpen(false)} className="px-3 py-1.5 rounded bg-slate-100 dark:bg-slate-800">Cancel</button>
              <button
                onClick={() => {
                  const url = sigCanvasRef.current?.toDataURL('image/png');
                  if (url) addAnnotationAt(60, 78, url);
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
