import React, { useEffect, useRef, useState } from 'react';
import {
  BarChart3,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Copy,
  Download,
  Grid,
  Image as ImageIcon,
  Layers,
  LayoutTemplate,
  MonitorPlay,
  Plus,
  Shapes,
  Square,
  Table as TableIcon,
  Trash2,
  Type,
  Upload,
  X,
} from 'lucide-react';
import type {
  ObjectAnimationType,
  OfficeDocument,
  PresentationData,
  SlideData,
  SlideElement,
  SlideTransitionType,
} from '../../types/office';
import {
  exportPresentationPdf,
  exportPresentationPptx,
  exportSlidePng,
  importPresentationFile,
} from '../../engines/officeInterop';
import { SvgChart } from '../charts/SvgChart';

interface PresentationEditorProps {
  doc: OfficeDocument;
  onChange: (updated: OfficeDocument) => void;
}

type PptTab = 'File' | 'Home' | 'Insert' | 'Design' | 'Transitions' | 'Animations' | 'Slide Show' | 'View';

const THEMES = [
  { name: 'Executive Slate', bg: '#0f172a', title: '#f8fafc', body: '#cbd5e1' },
  { name: 'Crisp Daylight', bg: '#ffffff', title: '#0f172a', body: '#334155' },
  { name: 'Cobalt Studio', bg: '#1e3a8a', title: '#ffffff', body: '#dbeafe' },
  { name: 'Nordic Stone', bg: '#f1f5f9', title: '#0f172a', body: '#475569' },
  { name: 'Forest Ledger', bg: '#064e3b', title: '#ecfdf5', body: '#a7f3d0' },
];

export const PresentationEditor: React.FC<PresentationEditorProps> = ({ doc, onChange }) => {
  const data: PresentationData = doc.pptData || {
    themeName: 'Crisp Daylight',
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
        background: '#ffffff',
        transition: 'fade',
        transitionDurationMs: 400,
        notes: '',
        elements: [],
      },
    ],
  };

  const [tab, setTab] = useState<PptTab>('Home');
  const [activeSlideIdx, setActiveSlideIdx] = useState(0);
  const [selectedElId, setSelectedElId] = useState<string | null>(null);
  const [editingElId, setEditingElId] = useState<string | null>(null);
  const [viewMode, setViewMode] = useState<'normal' | 'sorter'>('normal');
  const [showLayers, setShowLayers] = useState(true);
  const [slideshowMode, setSlideshowMode] = useState<'off' | 'fullscreen' | 'presenter'>('off');
  const [rehearsalSec, setRehearsalSec] = useState(0);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [canvasScale, setCanvasScale] = useState(0.85);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const imgInputRef = useRef<HTMLInputElement>(null);
  const canvasStageRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const el = canvasStageRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const updateScale = () => {
      const rect = el.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return;
      const sx = (rect.width - 36) / 960;
      const sy = (rect.height - 36) / 540;
      setCanvasScale(Math.max(0.35, Math.min(0.95, Math.min(sx, sy))));
    };
    updateScale();
    const ro = new ResizeObserver(updateScale);
    ro.observe(el);
    return () => ro.disconnect();
  }, [viewMode, showLayers]);

  const activeSlide = data.slides[Math.min(activeSlideIdx, data.slides.length - 1)] || data.slides[0];
  const selectedEl = activeSlide?.elements.find((e) => e.id === selectedElId) || null;

  useEffect(() => {
    if (slideshowMode === 'off') return;
    setRehearsalSec(0);
    const timer = setInterval(() => setRehearsalSec((s) => s + 1), 1000);
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'ArrowRight' || e.key === ' ') {
        setActiveSlideIdx((i) => Math.min(data.slides.length - 1, i + 1));
      } else if (e.key === 'ArrowLeft') {
        setActiveSlideIdx((i) => Math.max(0, i - 1));
      } else if (e.key === 'Escape') {
        setSlideshowMode('off');
      }
    };
    window.addEventListener('keydown', onKey);
    return () => {
      clearInterval(timer);
      window.removeEventListener('keydown', onKey);
    };
  }, [slideshowMode, data.slides.length]);

  const updatePpt = (patch: Partial<PresentationData>) => {
    onChange({ ...doc, updatedAt: Date.now(), pptData: { ...data, ...patch } });
  };

  const updateActiveSlide = (updater: (s: SlideData) => SlideData) => {
    updatePpt({
      slides: data.slides.map((s, idx) => (idx === activeSlideIdx ? updater(s) : s)),
    });
  };

  const updateElement = (elId: string, patch: Partial<SlideElement>) => {
    updateActiveSlide((s) => ({
      ...s,
      elements: s.elements.map((e) => (e.id === elId ? { ...e, ...patch } : e)),
    }));
  };

  const addSlide = (layout: SlideData['layout'] = 'title-content') => {
    const id = `slide-${Date.now()}`;
    const elements: SlideElement[] =
      layout === 'title'
        ? [
            { id: `el-${Date.now()}-1`, type: 'text', x: 80, y: 170, width: 800, height: 80, zIndex: 1, text: 'Presentation Title', fontSize: 40, fontWeight: 'bold', textColor: data.masterTitleColor },
            { id: `el-${Date.now()}-2`, type: 'text', x: 80, y: 265, width: 720, height: 50, zIndex: 2, text: 'Subtitle or presenter details', fontSize: 20, textColor: data.masterBodyColor },
          ]
        : layout === 'title-content'
        ? [
            { id: `el-${Date.now()}-1`, type: 'text', x: 64, y: 42, width: 832, height: 60, zIndex: 1, text: 'Slide Headline', fontSize: 30, fontWeight: 'bold', textColor: data.masterTitleColor },
            { id: `el-${Date.now()}-2`, type: 'text', x: 64, y: 124, width: 832, height: 340, zIndex: 2, text: '• Key point one\n• Key point two\n• Supporting insight', fontSize: 20, textColor: data.masterBodyColor },
          ]
        : layout === 'two-column'
        ? [
            { id: `el-${Date.now()}-1`, type: 'text', x: 64, y: 42, width: 832, height: 60, zIndex: 1, text: 'Two-Column Comparison', fontSize: 30, fontWeight: 'bold', textColor: data.masterTitleColor },
            { id: `el-${Date.now()}-2`, type: 'text', x: 64, y: 124, width: 400, height: 340, zIndex: 2, text: 'Left Column\n• Metric A\n• Metric B', fontSize: 18, textColor: data.masterBodyColor },
            { id: `el-${Date.now()}-3`, type: 'text', x: 496, y: 124, width: 400, height: 340, zIndex: 3, text: 'Right Column\n• Outcome A\n• Outcome B', fontSize: 18, textColor: data.masterBodyColor },
          ]
        : [];

    const newSlide: SlideData = {
      id,
      layout,
      background: data.masterBg || '#ffffff',
      transition: 'fade',
      transitionDurationMs: 400,
      notes: '',
      elements,
    };
    const nextSlides = [...data.slides];
    nextSlides.splice(activeSlideIdx + 1, 0, newSlide);
    updatePpt({ slides: nextSlides });
    setActiveSlideIdx(activeSlideIdx + 1);
    setSelectedElId(null);
  };

  const addElement = (partial: Omit<SlideElement, 'id' | 'zIndex'>) => {
    const id = `el-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`;
    const maxZ = activeSlide.elements.reduce((m, e) => Math.max(m, e.zIndex), 0);
    const el: SlideElement = { ...partial, id, zIndex: maxZ + 1 };
    updateActiveSlide((s) => ({ ...s, elements: [...s.elements, el] }));
    setSelectedElId(id);
  };

  const handleImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const res = await importPresentationFile(file);
      onChange({ ...doc, title: res.title || doc.title, updatedAt: Date.now(), pptData: res.data });
      setActiveSlideIdx(0);
      setStatusMsg(`Imported ${file.name} (${res.data.slides.length} slides)`);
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
        addElement({
          type: 'image',
          x: 180,
          y: 120,
          width: 360,
          height: 240,
          imageSrc: reader.result,
        });
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const startDrag = (e: React.MouseEvent, el: SlideElement, scale: number) => {
    if (editingElId === el.id) return;
    e.stopPropagation();
    setSelectedElId(el.id);
    const startX = e.clientX;
    const startY = e.clientY;
    const origX = el.x;
    const origY = el.y;

    const onMove = (m: MouseEvent) => {
      let nx = origX + (m.clientX - startX) / scale;
      let ny = origY + (m.clientY - startY) / scale;
      if (data.showGrid) {
        nx = Math.round(nx / 16) * 16;
        ny = Math.round(ny / 16) * 16;
      }
      updateElement(el.id, { x: Math.max(0, Math.min(920, nx)), y: Math.max(0, Math.min(500, ny)) });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const startResize = (e: React.MouseEvent, el: SlideElement, scale: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startX = e.clientX;
    const startY = e.clientY;
    const origW = el.width;
    const origH = el.height;

    const onMove = (m: MouseEvent) => {
      let nw = origW + (m.clientX - startX) / scale;
      let nh = origH + (m.clientY - startY) / scale;
      if (data.showGrid) {
        nw = Math.round(nw / 16) * 16;
        nh = Math.round(nh / 16) * 16;
      }
      updateElement(el.id, { width: Math.max(48, Math.min(960 - el.x, nw)), height: Math.max(32, Math.min(540 - el.y, nh)) });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const renderSlideElement = (el: SlideElement, interactive: boolean) => {
    const isSel = interactive && selectedElId === el.id;
    const isEditing = interactive && editingElId === el.id;

    return (
      <div
        key={el.id}
        onMouseDown={interactive ? (e) => startDrag(e, el, canvasScale) : undefined}
        onDoubleClick={
          interactive && (el.type === 'text' || el.type === 'shape' || el.type === 'action')
            ? (e) => {
                e.stopPropagation();
                setEditingElId(el.id);
              }
            : undefined
        }
        onClick={
          !interactive && el.type === 'action' && el.actionTargetSlide !== undefined
            ? () => setActiveSlideIdx(Math.max(0, Math.min(data.slides.length - 1, el.actionTargetSlide!)))
            : undefined
        }
        style={{
          position: 'absolute',
          left: el.x,
          top: el.y,
          width: el.width,
          height: el.height,
          zIndex: el.zIndex,
          opacity: el.opacity ?? 1,
          backgroundColor: el.type === 'shape' || el.type === 'action' ? el.fillColor || '#0f6cbd' : el.fillColor || 'transparent',
          backgroundImage: el.gradientCss || undefined,
          borderRadius: el.shapeKind === 'circle' ? '9999px' : el.shapeKind === 'rounded' || el.type === 'action' ? '10px' : '2px',
          border: el.borderWidth ? `${el.borderWidth}px solid ${el.borderColor || '#334155'}` : undefined,
        }}
        className={`${interactive ? 'cursor-move' : el.type === 'action' ? 'cursor-pointer' : ''} ${
          isSel ? 'ring-2 ring-[var(--office-accent)]' : ''
        }`}
      >
        {el.type === 'image' && el.imageSrc && (
          <img src={el.imageSrc} alt="Slide visual" className="w-full h-full object-contain pointer-events-none" />
        )}

        {el.type === 'table' && el.tableRows && (
          <table className="w-full h-full border-collapse text-xs bg-white/90 text-slate-900">
            <tbody>
              {el.tableRows.map((row, ri) => (
                <tr key={ri}>
                  {row.map((cell, ci) => (
                    <td
                      key={ci}
                      className={`border border-slate-300 px-2 py-1 ${ri === 0 ? 'font-semibold bg-slate-100' : ''}`}
                    >
                      {cell}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        )}

        {el.type === 'chart' && el.chartConfig && (
          <div className="w-full h-full bg-white/95 rounded p-2 border border-slate-200">
            <SvgChart
              type={el.chartConfig.type}
              title={el.chartConfig.title}
              labels={el.chartConfig.labels}
              series={el.chartConfig.series}
              width={el.width - 16}
              height={el.height - 16}
            />
          </div>
        )}

        {(el.type === 'text' || el.type === 'shape' || el.type === 'action') &&
          (isEditing ? (
            <textarea
              autoFocus
              value={el.text || ''}
              onChange={(e) => updateElement(el.id, { text: e.target.value })}
              onBlur={() => setEditingElId(null)}
              style={{
                fontSize: el.fontSize || 18,
                fontWeight: el.fontWeight || 'normal',
                color: el.textColor || '#0f172a',
                textAlign: el.textAlign || 'left',
              }}
              className="w-full h-full bg-transparent outline-none resize-none p-2"
            />
          ) : (
            <div
              style={{
                fontSize: el.fontSize || 18,
                fontWeight: el.fontWeight || 'normal',
                fontStyle: el.fontStyle || 'normal',
                color: el.textColor || '#0f172a',
                textAlign: el.textAlign || 'left',
              }}
              className="w-full h-full p-2 whitespace-pre-wrap overflow-hidden flex flex-col justify-start"
            >
              {el.text}
            </div>
          ))}
        {isSel && !isEditing && (
          <div
            onMouseDown={(e) => startResize(e, el, canvasScale)}
            title="Drag to resize"
            className="absolute -bottom-1.5 -right-1.5 w-3.5 h-3.5 rounded-sm bg-[var(--office-accent)] border-2 border-white shadow cursor-se-resize z-20"
          />
        )}
      </div>
    );
  };

  if (slideshowMode !== 'off') {
    const nextSlide = data.slides[activeSlideIdx + 1];
    const mins = String(Math.floor(rehearsalSec / 60)).padStart(2, '0');
    const secs = String(rehearsalSec % 60).padStart(2, '0');

    return (
      <div className="fixed inset-0 z-50 bg-slate-950 text-white flex flex-col">
        <div className="flex items-center justify-between px-4 py-2 bg-slate-900 border-b border-slate-800 text-xs">
          <div className="flex items-center gap-4">
            <span className="font-semibold">{doc.title} — {slideshowMode === 'presenter' ? 'Presenter View' : 'Slide Show'}</span>
            <span className="font-mono-tabular text-slate-400">Timer {mins}:{secs}</span>
            <span className="tabular-nums text-slate-400">Slide {activeSlideIdx + 1} / {data.slides.length}</span>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={() => setActiveSlideIdx((i) => Math.max(0, i - 1))} className="px-2.5 py-1 rounded bg-slate-800 hover:bg-slate-700 flex items-center gap-1">
              <ChevronLeft className="w-3.5 h-3.5" /> Prev
            </button>
            <button onClick={() => setActiveSlideIdx((i) => Math.min(data.slides.length - 1, i + 1))} className="px-2.5 py-1 rounded bg-slate-800 hover:bg-slate-700 flex items-center gap-1">
              Next <ChevronRight className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => setSlideshowMode('off')} className="px-2.5 py-1 rounded bg-rose-600 hover:bg-rose-500 flex items-center gap-1">
              <X className="w-3.5 h-3.5" /> End Show
            </button>
          </div>
        </div>

        <div className="flex-1 flex items-center justify-center p-6 gap-6 overflow-hidden">
          <div
            className="relative shadow-2xl overflow-hidden shrink-0"
            style={{
              width: slideshowMode === 'presenter' ? 680 : 960,
              height: slideshowMode === 'presenter' ? 382 : 540,
              background: activeSlide.backgroundGradient || activeSlide.background,
            }}
          >
            <div
              className="origin-top-left"
              style={{
                width: 960,
                height: 540,
                transform: `scale(${slideshowMode === 'presenter' ? 680 / 960 : 1})`,
              }}
            >
              {activeSlide.elements.map((el) => renderSlideElement(el, false))}
            </div>
          </div>

          {slideshowMode === 'presenter' && (
            <div className="w-80 flex flex-col gap-4 h-[382px]">
              <div className="p-3 rounded-lg bg-slate-900 border border-slate-800">
                <div className="text-[11px] text-slate-400 mb-1.5">Next Slide</div>
                {nextSlide ? (
                  <div className="relative h-36 overflow-hidden rounded border border-slate-700" style={{ background: nextSlide.background }}>
                    <div className="origin-top-left" style={{ width: 960, height: 540, transform: 'scale(0.28)' }}>
                      {nextSlide.elements.map((el) => renderSlideElement(el, false))}
                    </div>
                  </div>
                ) : (
                  <div className="h-36 rounded border border-slate-800 flex items-center justify-center text-xs text-slate-500">End of Presentation</div>
                )}
              </div>
              <div className="flex-1 p-3 rounded-lg bg-slate-900 border border-slate-800 overflow-y-auto">
                <div className="text-[11px] text-slate-400 mb-1">Speaker Notes</div>
                <p className="text-sm text-slate-200 whitespace-pre-wrap">{activeSlide.notes || 'No speaker notes for this slide.'}</p>
              </div>
            </div>
          )}
        </div>
      </div>
    );
  }

  return (
    <div className="flex flex-col h-full bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <input ref={fileInputRef} type="file" accept=".pptx,.odp" className="hidden" onChange={handleImport} />
      <input ref={imgInputRef} type="file" accept="image/*" className="hidden" onChange={handleInsertImage} />

      {/* Ribbon */}
      <div className="border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
        <div className="flex items-center justify-between px-3 pt-1.5 border-b border-slate-100 dark:border-slate-800">
          <div className="flex items-center gap-1 overflow-x-auto">
            {(['File', 'Home', 'Insert', 'Design', 'Transitions', 'Animations', 'Slide Show', 'View'] as PptTab[]).map((t) => (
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
          {statusMsg && <span className="text-xs text-sky-600 dark:text-sky-400 pr-2">{statusMsg}</span>}
        </div>

        <div className="flex flex-wrap items-center gap-1.5 px-3 py-2 min-h-[44px]">
          {tab === 'File' && (
            <>
              <button onClick={() => fileInputRef.current?.click()} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                <Upload className="w-3.5 h-3.5" /> Import PPTX / ODP
              </button>
              <button onClick={() => exportPresentationPptx(doc.title, data)} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                <Download className="w-3.5 h-3.5" /> Export PPTX
              </button>
              <button onClick={() => exportPresentationPdf(doc.title, data)} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export PDF</button>
              <button onClick={() => exportSlidePng(doc.title, activeSlide, activeSlideIdx)} className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">Export Current Slide PNG</button>
            </>
          )}

          {tab === 'Home' && (
            <>
              <button onClick={() => addSlide('title-content')} className="flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                <Plus className="w-3.5 h-3.5" /> New Slide
              </button>
              <select
                value={activeSlide.layout}
                onChange={(e) => addSlide(e.target.value as SlideData['layout'])}
                className="px-2 py-1 text-xs rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800"
              >
                <option value="title">Add Title Slide</option>
                <option value="title-content">Add Title + Content</option>
                <option value="two-column">Add Two-Column</option>
                <option value="blank">Add Blank Slide</option>
              </select>
              <button
                onClick={() => {
                  const clone: SlideData = { ...JSON.parse(JSON.stringify(activeSlide)), id: `slide-${Date.now()}` };
                  const next = [...data.slides];
                  next.splice(activeSlideIdx + 1, 0, clone);
                  updatePpt({ slides: next });
                  setActiveSlideIdx(activeSlideIdx + 1);
                }}
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <Copy className="w-3.5 h-3.5" /> Duplicate
              </button>
              {data.slides.length > 1 && (
                <button
                  onClick={() => {
                    const next = data.slides.filter((_, idx) => idx !== activeSlideIdx);
                    updatePpt({ slides: next });
                    setActiveSlideIdx(Math.max(0, activeSlideIdx - 1));
                  }}
                  className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 text-rose-600 whitespace-nowrap"
                >
                  <Trash2 className="w-3.5 h-3.5" /> Delete Slide
                </button>
              )}
              <div className="h-5 w-px bg-slate-200 dark:bg-slate-700 mx-1" />
              <button
                onClick={() =>
                  addElement({ type: 'text', x: 140, y: 160, width: 340, height: 80, text: 'Double-click to edit text', fontSize: 22, textColor: data.masterTitleColor })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <Type className="w-3.5 h-3.5" /> Text Box
              </button>
            </>
          )}

          {tab === 'Insert' && (
            <>
              <button
                onClick={() =>
                  addElement({ type: 'text', x: 120, y: 150, width: 360, height: 90, text: 'New Text Block', fontSize: 22, textColor: '#0f172a' })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <Type className="w-3.5 h-3.5" /> Text Box
              </button>
              <button
                onClick={() =>
                  addElement({ type: 'shape', shapeKind: 'rounded', x: 180, y: 140, width: 220, height: 120, fillColor: '#0f6cbd', textColor: '#ffffff', text: 'Key Callout', fontSize: 18, fontWeight: 'bold', textAlign: 'center' })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <Square className="w-3.5 h-3.5" /> Rounded Box
              </button>
              <button
                onClick={() =>
                  addElement({ type: 'shape', shapeKind: 'circle', x: 240, y: 160, width: 150, height: 150, fillColor: '#0d9488', textColor: '#ffffff', text: '100%', fontSize: 24, fontWeight: 'bold', textAlign: 'center' })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <Shapes className="w-3.5 h-3.5" /> Circle Badge
              </button>
              <button onClick={() => imgInputRef.current?.click()} className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                <ImageIcon className="w-3.5 h-3.5" /> Image
              </button>
              <button
                onClick={() =>
                  addElement({
                    type: 'table',
                    x: 100,
                    y: 130,
                    width: 460,
                    height: 170,
                    tableRows: [
                      ['Milestone', 'Owner', 'Target'],
                      ['Phase 1', 'Core Team', 'Q1'],
                      ['Phase 2', 'Operations', 'Q2'],
                    ],
                  })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <TableIcon className="w-3.5 h-3.5" /> Table
              </button>
              <button
                onClick={() =>
                  addElement({
                    type: 'chart',
                    x: 420,
                    y: 120,
                    width: 420,
                    height: 280,
                    chartConfig: {
                      type: 'column',
                      title: 'Performance Trajectory',
                      labels: ['Q1', 'Q2', 'Q3', 'Q4'],
                      series: [{ name: 'Revenue', values: [42, 58, 71, 89], color: '#0f6cbd' }],
                    },
                  })
                }
                className="flex items-center gap-1 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                <BarChart3 className="w-3.5 h-3.5" /> Chart
              </button>
              <button
                onClick={() =>
                  addElement({
                    type: 'action',
                    x: 680,
                    y: 440,
                    width: 210,
                    height: 48,
                    fillColor: '#0f6cbd',
                    textColor: '#ffffff',
                    text: 'Next Section →',
                    fontSize: 15,
                    fontWeight: 'bold',
                    textAlign: 'center',
                    actionTargetSlide: Math.min(data.slides.length - 1, activeSlideIdx + 1),
                  })
                }
                className="px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap"
              >
                Action Button
              </button>
            </>
          )}

          {tab === 'Design' && (
            <>
              <span className="text-xs text-slate-500 mr-1">Slide Master Themes:</span>
              {THEMES.map((th) => (
                <button
                  key={th.name}
                  onClick={() =>
                    updatePpt({
                      themeName: th.name,
                      masterBg: th.bg,
                      masterTitleColor: th.title,
                      masterBodyColor: th.body,
                      slides: data.slides.map((s) => ({ ...s, background: th.bg })),
                    })
                  }
                  className="px-2.5 py-1.5 text-xs rounded border border-slate-200 dark:border-slate-700 flex items-center gap-1.5 whitespace-nowrap"
                >
                  <span className="w-3 h-3 rounded-sm border border-slate-400" style={{ backgroundColor: th.bg }} />
                  {th.name}
                </button>
              ))}
              <label className="flex items-center gap-1.5 text-xs ml-auto">
                <span>Slide Background:</span>
                <input type="color" value={activeSlide.background} onChange={(e) => updateActiveSlide((s) => ({ ...s, background: e.target.value }))} />
              </label>
            </>
          )}

          {tab === 'Transitions' && (
            <>
              <span className="text-xs text-slate-500 mr-1">Slide Transition:</span>
              {(['none', 'fade', 'slide', 'zoom', 'wipe'] as SlideTransitionType[]).map((tr) => (
                <button
                  key={tr}
                  onClick={() => updateActiveSlide((s) => ({ ...s, transition: tr }))}
                  className={`px-3 py-1.5 text-xs rounded capitalize ${
                    activeSlide.transition === tr ? 'bg-[var(--office-accent)] text-white' : 'bg-slate-100 dark:bg-slate-800'
                  }`}
                >
                  {tr}
                </button>
              ))}
            </>
          )}

          {tab === 'Animations' && (
            <>
              <span className="text-xs text-slate-500 mr-1">
                {selectedEl ? 'Selected Object Entrance/Effect:' : 'Select an element on the slide to animate:'}
              </span>
              {(['none', 'fade-in', 'fly-in', 'zoom-in', 'pulse', 'fade-out'] as ObjectAnimationType[]).map((anim) => (
                <button
                  key={anim}
                  disabled={!selectedEl}
                  onClick={() => selectedEl && updateElement(selectedEl.id, { animation: anim })}
                  className={`px-2.5 py-1.5 text-xs rounded capitalize disabled:opacity-40 ${
                    selectedEl?.animation === anim ? 'bg-[var(--office-accent)] text-white' : 'bg-slate-100 dark:bg-slate-800'
                  }`}
                >
                  {anim}
                </button>
              ))}
            </>
          )}

          {tab === 'Slide Show' && (
            <>
              <button onClick={() => setSlideshowMode('fullscreen')} className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded bg-[var(--office-accent)] text-white whitespace-nowrap">
                <MonitorPlay className="w-3.5 h-3.5" /> Start Slide Show
              </button>
              <button onClick={() => setSlideshowMode('presenter')} className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                Presenter View (Notes + Timer)
              </button>
            </>
          )}

          {tab === 'View' && (
            <>
              <button onClick={() => setViewMode(viewMode === 'normal' ? 'sorter' : 'normal')} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                <LayoutTemplate className="w-3.5 h-3.5" /> {viewMode === 'normal' ? 'Slide Sorter' : 'Normal View'}
              </button>
              <button onClick={() => updatePpt({ showGrid: !data.showGrid })} className={`flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded whitespace-nowrap ${data.showGrid ? 'bg-[var(--office-accent)] text-white' : 'bg-slate-100 dark:bg-slate-800'}`}>
                <Grid className="w-3.5 h-3.5" /> Snap Grid
              </button>
              <button onClick={() => setShowLayers((v) => !v)} className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs rounded bg-slate-100 dark:bg-slate-800 whitespace-nowrap">
                <Layers className="w-3.5 h-3.5" /> Inspector &amp; Layers
              </button>
            </>
          )}
        </div>
      </div>

      {/* Body */}
      {viewMode === 'sorter' ? (
        <div className="flex-1 overflow-auto p-6 grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-5 content-start">
          {data.slides.map((sl, idx) => (
            <div
              key={sl.id}
              onClick={() => {
                setActiveSlideIdx(idx);
                setViewMode('normal');
              }}
              className={`rounded-lg border p-2 bg-white dark:bg-slate-900 cursor-pointer ${
                idx === activeSlideIdx ? 'ring-2 ring-[var(--office-accent)] border-[var(--office-accent)]' : 'border-slate-200 dark:border-slate-800'
              }`}
            >
              <div className="relative h-36 overflow-hidden rounded border border-slate-200" style={{ background: sl.background }}>
                <div className="origin-top-left" style={{ width: 960, height: 540, transform: 'scale(0.26)' }}>
                  {sl.elements.map((el) => renderSlideElement(el, false))}
                </div>
              </div>
              <div className="mt-2 flex items-center justify-between text-xs text-slate-500">
                <span className="font-medium tabular-nums">Slide {idx + 1}</span>
                <span>{sl.transition}</span>
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="flex flex-1 min-h-0 overflow-hidden">
          {/* Slide Thumbnail Rail */}
          <aside className="w-52 border-r border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-2.5 overflow-y-auto space-y-2.5 shrink-0">
            {data.slides.map((sl, idx) => (
              <div
                key={sl.id}
                onClick={() => {
                  setActiveSlideIdx(idx);
                  setSelectedElId(null);
                }}
                className={`group rounded-md border p-1.5 cursor-pointer transition-colors ${
                  idx === activeSlideIdx
                    ? 'border-[var(--office-accent)] ring-2 ring-[var(--office-accent)]/30 bg-sky-50/40 dark:bg-sky-950/20'
                    : 'border-slate-200 dark:border-slate-800 hover:border-slate-300'
                }`}
              >
                <div className="flex items-center justify-between text-[11px] text-slate-500 mb-1">
                  <span className="font-mono-tabular font-semibold">{idx + 1}</span>
                  <div className="flex items-center gap-0.5 opacity-0 group-hover:opacity-100">
                    {idx > 0 && (
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          const next = [...data.slides];
                          [next[idx - 1], next[idx]] = [next[idx], next[idx - 1]];
                          updatePpt({ slides: next });
                          setActiveSlideIdx(idx - 1);
                        }}
                        className="p-0.5 hover:text-slate-900"
                      >
                        <ChevronUp className="w-3 h-3" />
                      </button>
                    )}
                    {idx < data.slides.length - 1 && (
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          const next = [...data.slides];
                          [next[idx + 1], next[idx]] = [next[idx], next[idx + 1]];
                          updatePpt({ slides: next });
                          setActiveSlideIdx(idx + 1);
                        }}
                        className="p-0.5 hover:text-slate-900"
                      >
                        <ChevronDown className="w-3 h-3" />
                      </button>
                    )}
                  </div>
                </div>
                <div className="relative h-24 overflow-hidden rounded border border-slate-200" style={{ background: sl.background }}>
                  <div className="origin-top-left pointer-events-none" style={{ width: 960, height: 540, transform: 'scale(0.185)' }}>
                    {sl.elements.map((el) => renderSlideElement(el, false))}
                  </div>
                </div>
              </div>
            ))}
          </aside>

          {/* Center Slide Canvas + Speaker Notes */}
          <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
            <div
              ref={canvasStageRef}
              onClick={() => {
                setSelectedElId(null);
                setEditingElId(null);
              }}
              className="flex-1 overflow-auto flex items-center justify-center p-4"
            >
              <div
                className="relative shadow-lg border border-slate-300 dark:border-slate-700 overflow-hidden shrink-0"
                style={{
                  width: Math.round(960 * canvasScale),
                  height: Math.round(540 * canvasScale),
                  background: activeSlide.backgroundGradient || activeSlide.background,
                  backgroundImage: data.showGrid
                    ? 'radial-gradient(rgba(148,163,184,0.35) 1px, transparent 1px)'
                    : undefined,
                  backgroundSize: data.showGrid ? '16px 16px' : undefined,
                }}
              >
                <div className="origin-top-left relative" style={{ width: 960, height: 540, transform: `scale(${canvasScale})` }}>
                  {activeSlide.elements.map((el) => renderSlideElement(el, true))}
                </div>
              </div>
            </div>

            <div className="h-24 border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 px-4 py-2 shrink-0 flex flex-col">
              <span className="text-[11px] font-semibold text-slate-500 mb-1">Speaker Notes — Slide {activeSlideIdx + 1}</span>
              <textarea
                value={activeSlide.notes}
                onChange={(e) => updateActiveSlide((s) => ({ ...s, notes: e.target.value }))}
                placeholder="Click to add presenter notes..."
                className="flex-1 w-full bg-transparent text-xs outline-none resize-none"
              />
            </div>
          </div>

          {/* Right Layers & Properties Panel */}
          {showLayers && (
            <aside className="w-72 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-3 overflow-y-auto shrink-0 space-y-4 text-xs">
              <div>
                <h4 className="font-semibold text-slate-500 uppercase tracking-wider mb-2">Object Properties</h4>
                {!selectedEl ? (
                  <p className="text-slate-400">Click an element on the slide to adjust typography, fill, position, or layers.</p>
                ) : (
                  <div className="space-y-2.5">
                    <div className="grid grid-cols-2 gap-2">
                      <label>
                        <span className="text-[11px] text-slate-500">Width</span>
                        <input type="number" value={Math.round(selectedEl.width)} onChange={(e) => updateElement(selectedEl.id, { width: Math.max(40, Number(e.target.value)) })} className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
                      </label>
                      <label>
                        <span className="text-[11px] text-slate-500">Height</span>
                        <input type="number" value={Math.round(selectedEl.height)} onChange={(e) => updateElement(selectedEl.id, { height: Math.max(30, Number(e.target.value)) })} className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
                      </label>
                    </div>
                    {(selectedEl.type === 'text' || selectedEl.type === 'shape' || selectedEl.type === 'action') && (
                      <>
                        <label className="block">
                          <span className="text-[11px] text-slate-500">Font Size</span>
                          <input type="number" min={10} max={72} value={selectedEl.fontSize || 18} onChange={(e) => updateElement(selectedEl.id, { fontSize: Number(e.target.value) })} className="mt-0.5 w-full px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 tabular-nums" />
                        </label>
                        <div className="flex items-center justify-between">
                          <span>Text Color</span>
                          <input type="color" value={selectedEl.textColor || '#0f172a'} onChange={(e) => updateElement(selectedEl.id, { textColor: e.target.value })} />
                        </div>
                        <div className="flex items-center justify-between">
                          <span>Fill Color</span>
                          <input type="color" value={selectedEl.fillColor || '#ffffff'} onChange={(e) => updateElement(selectedEl.id, { fillColor: e.target.value })} />
                        </div>
                        <div className="flex gap-1.5">
                          <button onClick={() => updateElement(selectedEl.id, { fontWeight: selectedEl.fontWeight === 'bold' ? 'normal' : 'bold' })} className="flex-1 py-1 rounded border border-slate-200 dark:border-slate-700 font-bold">B</button>
                          <button onClick={() => updateElement(selectedEl.id, { textAlign: 'left' })} className="flex-1 py-1 rounded border border-slate-200 dark:border-slate-700">Left</button>
                          <button onClick={() => updateElement(selectedEl.id, { textAlign: 'center' })} className="flex-1 py-1 rounded border border-slate-200 dark:border-slate-700">Center</button>
                        </div>
                      </>
                    )}
                    <div className="flex gap-1.5 pt-1">
                      <button onClick={() => updateElement(selectedEl.id, { zIndex: selectedEl.zIndex + 1 })} className="flex-1 py-1 rounded bg-slate-100 dark:bg-slate-800">Bring Front</button>
                      <button
                        onClick={() => {
                          updateActiveSlide((s) => ({ ...s, elements: s.elements.filter((e) => e.id !== selectedEl.id) }));
                          setSelectedElId(null);
                        }}
                        className="flex-1 py-1 rounded bg-rose-50 dark:bg-rose-950/40 text-rose-600"
                      >
                        Delete
                      </button>
                    </div>
                  </div>
                )}
              </div>

              <div className="pt-3 border-t border-slate-200 dark:border-slate-800">
                <h4 className="font-semibold text-slate-500 uppercase tracking-wider mb-2">Slide Layers ({activeSlide.elements.length})</h4>
                <div className="space-y-1">
                  {[...activeSlide.elements].sort((a, b) => b.zIndex - a.zIndex).map((el) => (
                    <div
                      key={el.id}
                      onClick={() => setSelectedElId(el.id)}
                      className={`px-2 py-1.5 rounded cursor-pointer truncate flex items-center justify-between ${
                        selectedElId === el.id ? 'bg-sky-50 dark:bg-sky-950/40 text-[var(--office-accent)] font-medium' : 'hover:bg-slate-100 dark:hover:bg-slate-800'
                      }`}
                    >
                      <span className="truncate">{el.type.toUpperCase()}: {el.text?.slice(0, 18) || el.chartConfig?.title || el.id}</span>
                      <span className="text-[10px] text-slate-400">z{el.zIndex}</span>
                    </div>
                  ))}
                </div>
              </div>
            </aside>
          )}
        </div>
      )}
    </div>
  );
};
