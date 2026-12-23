import { PDFDocument, StandardFonts, rgb, degrees } from 'pdf-lib';
import JSZip from 'jszip';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type { PdfAnnotation, PdfDocData, WordDocData } from '../types/office';

if (typeof window !== 'undefined' && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;
}

export function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

export function base64ToUint8(b64: string): Uint8Array {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function formatByteSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function escapeHtmlText(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export async function createBlankPdf(title: string, pages = 2): Promise<PdfDocData> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.HelveticaBold);
  const body = await pdf.embedFont(StandardFonts.Helvetica);

  for (let i = 0; i < pages; i++) {
    const page = pdf.addPage([595.28, 841.89]);
    page.drawText(`${title} — Page ${i + 1}`.replace(/[^\x20-\x7E]/g, ''), {
      x: 54,
      y: 770,
      size: 18,
      font,
      color: rgb(0.08, 0.12, 0.2),
    });
    page.drawText(
      i === 0
        ? 'Created locally with Ultimate PDF. Use Edit in Word to reflow text, or iLovePDF Tools to merge, split, compress, and convert.'
        : 'Additional workspace page ready for annotations, stamps, watermarks, page numbers, and signatures.',
      {
        x: 54,
        y: 740,
        size: 10.5,
        font: body,
        color: rgb(0.32, 0.36, 0.44),
      }
    );
  }

  const bytes = await pdf.save();
  return {
    fileName: `${title}.pdf`,
    base64Pdf: uint8ToBase64(bytes),
    pageCount: pages,
    pageLabels: Array.from({ length: pages }, (_, i) => `Page ${i + 1}`),
    rotations: {},
    annotations: [],
  };
}

export async function loadPdfFromFile(file: File): Promise<PdfDocData> {
  const buf = new Uint8Array(await file.arrayBuffer());
  const pdf = await PDFDocument.load(buf, { ignoreEncryption: true });
  const count = pdf.getPageCount();
  return {
    fileName: file.name,
    base64Pdf: uint8ToBase64(buf),
    pageCount: count,
    pageLabels: Array.from({ length: count }, (_, i) => `Page ${i + 1}`),
    rotations: {},
    annotations: [],
  };
}

export async function mergePdfBuffers(buffers: Uint8Array[]): Promise<{ bytes: Uint8Array; pageCount: number }> {
  const merged = await PDFDocument.create();
  for (const buf of buffers) {
    const src = await PDFDocument.load(buf, { ignoreEncryption: true });
    const copied = await merged.copyPages(src, src.getPageIndices());
    copied.forEach((p) => merged.addPage(p));
  }
  const bytes = await merged.save();
  return { bytes, pageCount: merged.getPageCount() };
}

export async function splitPdfRange(base64Pdf: string, startPage1: number, endPage1: number): Promise<Uint8Array> {
  const src = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const out = await PDFDocument.create();
  const s = Math.max(0, startPage1 - 1);
  const e = Math.min(src.getPageCount() - 1, endPage1 - 1);
  const indices: number[] = [];
  for (let i = s; i <= e; i++) indices.push(i);
  const copied = await out.copyPages(src, indices);
  copied.forEach((p) => out.addPage(p));
  return out.save();
}

export async function splitPdfAllPagesZip(base64Pdf: string, baseTitle: string): Promise<Blob> {
  const src = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const zip = new JSZip();
  const count = src.getPageCount();
  const cleanTitle = baseTitle.replace(/\.pdf$/i, '') || 'document';
  for (let i = 0; i < count; i++) {
    const single = await PDFDocument.create();
    const [copied] = await single.copyPages(src, [i]);
    single.addPage(copied);
    const bytes = await single.save();
    zip.file(`${cleanTitle}_page_${String(i + 1).padStart(2, '0')}.pdf`, bytes);
  }
  return zip.generateAsync({ type: 'blob' });
}

export function parsePageRangeExpression(expr: string, maxPages: number): number[] {
  const out = new Set<number>();
  const parts = expr.split(/[\s,;]+/).filter(Boolean);
  for (const part of parts) {
    const m = part.match(/^(\d+)-(\d+)$/);
    if (m) {
      const a = Math.max(1, Math.min(maxPages, Number(m[1])));
      const b = Math.max(1, Math.min(maxPages, Number(m[2])));
      for (let i = Math.min(a, b); i <= Math.max(a, b); i++) out.add(i - 1);
    } else if (/^\d+$/.test(part)) {
      const n = Number(part);
      if (n >= 1 && n <= maxPages) out.add(n - 1);
    }
  }
  return Array.from(out).sort((a, b) => a - b);
}

export async function removePagesFromPdf(base64Pdf: string, removeExpr: string): Promise<{ bytes: Uint8Array; pageCount: number; removed: number }> {
  const src = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const total = src.getPageCount();
  const toRemove = new Set(parsePageRangeExpression(removeExpr, total));
  const keep = src.getPageIndices().filter((i) => !toRemove.has(i));
  if (keep.length === 0) {
    throw new Error('Cannot remove every page from the PDF.');
  }
  const out = await PDFDocument.create();
  const copied = await out.copyPages(src, keep);
  copied.forEach((p) => out.addPage(p));
  const bytes = await out.save();
  return { bytes, pageCount: keep.length, removed: total - keep.length };
}

export async function insertBlankPageIntoPdf(base64Pdf: string, afterIndex0: number): Promise<{ bytes: Uint8Array; pageCount: number }> {
  const pdf = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const refPage = pdf.getPage(Math.min(Math.max(0, afterIndex0), pdf.getPageCount() - 1));
  const { width, height } = refPage.getSize();
  pdf.insertPage(Math.min(pdf.getPageCount(), afterIndex0 + 1), [width, height]);
  const bytes = await pdf.save();
  return { bytes, pageCount: pdf.getPageCount() };
}

export async function duplicatePageInPdf(base64Pdf: string, pageIndex0: number): Promise<{ bytes: Uint8Array; pageCount: number }> {
  const pdf = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const [dup] = await pdf.copyPages(pdf, [Math.min(Math.max(0, pageIndex0), pdf.getPageCount() - 1)]);
  pdf.insertPage(Math.min(pdf.getPageCount(), pageIndex0 + 1), dup);
  const bytes = await pdf.save();
  return { bytes, pageCount: pdf.getPageCount() };
}

export async function cropPdfMargins(base64Pdf: string, marginPt: number): Promise<Uint8Array> {
  const pdf = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const m = Math.max(0, Math.min(120, marginPt));
  for (const page of pdf.getPages()) {
    const { width, height } = page.getSize();
    const w = Math.max(100, width - m * 2);
    const h = Math.max(100, height - m * 2);
    page.setCropBox(m, m, w, h);
    page.setMediaBox(m, m, w, h);
  }
  return pdf.save();
}

export async function unlockOrRepairPdf(base64Pdf: string): Promise<Uint8Array> {
  const src = await PDFDocument.load(base64ToUint8(base64Pdf), { ignoreEncryption: true });
  const rebuilt = await PDFDocument.create();
  const copied = await rebuilt.copyPages(src, src.getPageIndices());
  copied.forEach((p) => rebuilt.addPage(p));
  return rebuilt.save({ useObjectStreams: true });
}

export async function compressPdfClientSide(
  base64Pdf: string,
  level: 'extreme' | 'recommended' | 'less',
  onProgress?: (pct: number) => void
): Promise<{ bytes: Uint8Array; beforeBytes: number; afterBytes: number }> {
  const srcBytes = base64ToUint8(base64Pdf);
  const beforeBytes = srcBytes.byteLength;
  const preset =
    level === 'extreme'
      ? { scale: 1.0, quality: 0.45 }
      : level === 'recommended'
      ? { scale: 1.35, quality: 0.68 }
      : { scale: 1.7, quality: 0.84 };

  const task = pdfjsLib.getDocument({ data: srcBytes });
  const proxy = await task.promise;
  const out = await PDFDocument.create();

  try {
    for (let i = 1; i <= proxy.numPages; i++) {
      const page = await proxy.getPage(i);
      const baseVp = page.getViewport({ scale: 1 });
      const vp = page.getViewport({ scale: preset.scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.floor(vp.width));
      canvas.height = Math.max(1, Math.floor(vp.height));
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp, canvas }).promise;
      }
      const dataUrl = canvas.toDataURL('image/jpeg', preset.quality);
      const jpgBytes = await fetch(dataUrl).then((r) => r.arrayBuffer());
      const jpg = await out.embedJpg(jpgBytes);
      const newPage = out.addPage([baseVp.width, baseVp.height]);
      newPage.drawImage(jpg, { x: 0, y: 0, width: baseVp.width, height: baseVp.height });
      onProgress?.(Math.round((i / proxy.numPages) * 100));
    }
  } finally {
    void proxy.cleanup();
    void task.destroy();
  }

  const outBytes = await out.save({ useObjectStreams: true });
  return { bytes: outBytes, beforeBytes, afterBytes: outBytes.byteLength };
}

export async function convertPdfToImages(
  base64Pdf: string,
  format: 'png' | 'jpeg' = 'png',
  scale = 1.6,
  onProgress?: (pct: number) => void
): Promise<{ fileName: string; blob: Blob }[]> {
  const task = pdfjsLib.getDocument({ data: base64ToUint8(base64Pdf) });
  const proxy = await task.promise;
  const results: { fileName: string; blob: Blob }[] = [];
  const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const ext = format === 'jpeg' ? 'jpg' : 'png';

  try {
    for (let i = 1; i <= proxy.numPages; i++) {
      const page = await proxy.getPage(i);
      const vp = page.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.floor(vp.width));
      canvas.height = Math.max(1, Math.floor(vp.height));
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp, canvas }).promise;
      }
      const blob = await new Promise<Blob>((resolve, reject) =>
        canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Image export failed'))), mime, format === 'jpeg' ? 0.9 : undefined)
      );
      results.push({ fileName: `page_${String(i).padStart(2, '0')}.${ext}`, blob });
      onProgress?.(Math.round((i / proxy.numPages) * 100));
    }
  } finally {
    void proxy.cleanup();
    void task.destroy();
  }

  return results;
}

export async function convertImagesToPdf(
  files: File[],
  pageMode: 'fit' | 'a4-portrait' | 'a4-landscape' = 'a4-portrait',
  marginPt = 24
): Promise<{ bytes: Uint8Array; pageCount: number }> {
  const pdf = await PDFDocument.create();
  for (const file of files) {
    const buf = await file.arrayBuffer();
    const isPng = file.type === 'image/png' || file.name.toLowerCase().endsWith('.png');
    let img;
    if (isPng) {
      img = await pdf.embedPng(buf);
    } else if (file.type === 'image/jpeg' || /\.jpe?g$/i.test(file.name)) {
      img = await pdf.embedJpg(buf);
    } else {
      // Convert WebP / GIF / BMP via offscreen canvas to PNG
      const url = URL.createObjectURL(file);
      const el = await new Promise<HTMLImageElement>((resolve, reject) => {
        const im = new Image();
        im.onload = () => resolve(im);
        im.onerror = reject;
        im.src = url;
      });
      const c = document.createElement('canvas');
      c.width = el.naturalWidth || 800;
      c.height = el.naturalHeight || 600;
      c.getContext('2d')?.drawImage(el, 0, 0);
      URL.revokeObjectURL(url);
      const pngData = await fetch(c.toDataURL('image/png')).then((r) => r.arrayBuffer());
      img = await pdf.embedPng(pngData);
    }

    if (pageMode === 'fit') {
      const page = pdf.addPage([img.width + marginPt * 2, img.height + marginPt * 2]);
      page.drawImage(img, { x: marginPt, y: marginPt, width: img.width, height: img.height });
    } else {
      const pw = pageMode === 'a4-landscape' ? 841.89 : 595.28;
      const ph = pageMode === 'a4-landscape' ? 595.28 : 841.89;
      const availW = pw - marginPt * 2;
      const availH = ph - marginPt * 2;
      const ratio = Math.min(availW / img.width, availH / img.height, 1);
      const dw = img.width * ratio;
      const dh = img.height * ratio;
      const page = pdf.addPage([pw, ph]);
      page.drawImage(img, { x: (pw - dw) / 2, y: (ph - dh) / 2, width: dw, height: dh });
    }
  }
  const bytes = await pdf.save();
  return { bytes, pageCount: pdf.getPageCount() };
}

export async function extractPlainTextFromPdf(base64Pdf: string): Promise<{ text: string; pageCount: number }> {
  const task = pdfjsLib.getDocument({ data: base64ToUint8(base64Pdf) });
  const proxy = await task.promise;
  const pageChunks: string[] = [];

  try {
    for (let i = 1; i <= proxy.numPages; i++) {
      const page = await proxy.getPage(i);
      const tc = await page.getTextContent();
      let lastY: number | null = null;
      const lines: string[] = [];
      let curLine = '';
      for (const item of tc.items as Array<{ str?: string; transform?: number[] }>) {
        if (!item.str) continue;
        const y = item.transform?.[5] ?? 0;
        if (lastY !== null && Math.abs(y - lastY) > 4) {
          if (curLine.trim()) lines.push(curLine.trim());
          curLine = item.str;
        } else {
          curLine += (curLine && !curLine.endsWith(' ') && !item.str.startsWith(' ') ? ' ' : '') + item.str;
        }
        lastY = y;
      }
      if (curLine.trim()) lines.push(curLine.trim());
      pageChunks.push(`--- Page ${i} ---\n${lines.join('\n')}`);
    }
    return { text: pageChunks.join('\n\n'), pageCount: proxy.numPages };
  } finally {
    void proxy.cleanup();
    void task.destroy();
  }
}

interface PdfRun {
  text: string;
  x: number;
  y: number;
  fontSize: number;
  bold: boolean;
  italic: boolean;
  width: number;
}

interface PdfLine {
  y: number;
  fontSize: number;
  runs: PdfRun[];
}

/**
 * Microsoft Word-style PDF Reflow: parses real PDF text runs, typography,
 * lists, headings, and multi-column table rows into clean editable Word HTML.
 */
export async function convertPdfToWordHtml(
  base64Pdf: string,
  options?: { includePageBreaks?: boolean; includePageImagesFallback?: boolean }
): Promise<{ html: string; pageCount: number; wordData: Partial<WordDocData>; plainText: string }> {
  const includePageBreaks = options?.includePageBreaks ?? true;
  const includePageImagesFallback = options?.includePageImagesFallback ?? false;

  const task = pdfjsLib.getDocument({ data: base64ToUint8(base64Pdf) });
  const proxy = await task.promise;
  const htmlPages: string[] = [];
  const plainParts: string[] = [];
  let isLandscape = false;

  try {
    // First pass: estimate body font size across document
    const allFontSizes: number[] = [];
    const pageRunsList: { runs: PdfRun[]; width: number; height: number }[] = [];

    for (let p = 1; p <= proxy.numPages; p++) {
      const page = await proxy.getPage(p);
      const vp = page.getViewport({ scale: 1 });
      if (p === 1 && vp.width > vp.height) isLandscape = true;

      const tc = await page.getTextContent();
      const styles = (tc as unknown as { styles?: Record<string, { fontFamily?: string }> }).styles || {};
      const runs: PdfRun[] = [];

      for (const rawItem of tc.items as Array<{
        str?: string;
        transform?: number[];
        width?: number;
        height?: number;
        fontName?: string;
      }>) {
        const str = rawItem.str ?? '';
        if (!str.trim()) continue;
        const t = rawItem.transform || [12, 0, 0, 12, 0, 0];
        const fontSize = Math.max(6, Math.round(Math.hypot(t[0], t[1]) * 10) / 10 || rawItem.height || 12);
        const fName = `${rawItem.fontName || ''} ${styles[rawItem.fontName || '']?.fontFamily || ''}`.toLowerCase();
        const bold = /bold|black|heavy|semibold|demi/.test(fName);
        const italic = /italic|oblique/.test(fName);
        runs.push({
          text: str,
          x: t[4] || 0,
          y: t[5] || 0,
          fontSize,
          bold,
          italic,
          width: rawItem.width || 0,
        });
        allFontSizes.push(Math.round(fontSize));
      }

      pageRunsList.push({ runs, width: vp.width, height: vp.height });
    }

    // Determine modal/median body font size
    let bodyFontSize = 11;
    if (allFontSizes.length > 0) {
      const freq = new Map<number, number>();
      for (const fs of allFontSizes) freq.set(fs, (freq.get(fs) || 0) + 1);
      let bestCount = 0;
      freq.forEach((count, sz) => {
        if (count > bestCount) {
          bestCount = count;
          bodyFontSize = sz;
        }
      });
    }

    const formatRunHtml = (r: PdfRun) => {
      let s = escapeHtmlText(r.text);
      if (r.bold) s = `<strong>${s}</strong>`;
      if (r.italic) s = `<em>${s}</em>`;
      return s;
    };

    const joinLineRuns = (runs: PdfRun[]): { html: string; text: string; cells: PdfRun[][] } => {
      const sorted = [...runs].sort((a, b) => a.x - b.x);
      let html = '';
      let text = '';
      const cells: PdfRun[][] = [];
      let curCell: PdfRun[] = [];

      sorted.forEach((r, idx) => {
        if (idx === 0) {
          html += formatRunHtml(r);
          text += r.text;
          curCell = [r];
          return;
        }
        const prev = sorted[idx - 1];
        const gap = r.x - (prev.x + prev.width);
        if (gap > Math.max(24, r.fontSize * 2.1)) {
          cells.push(curCell);
          curCell = [r];
          html += ' &emsp; ' + formatRunHtml(r);
          text += '\t' + r.text;
        } else {
          curCell.push(r);
          const needsSpace = gap > 1.8 && !prev.text.endsWith(' ') && !r.text.startsWith(' ');
          html += (needsSpace ? ' ' : '') + formatRunHtml(r);
          text += (needsSpace ? ' ' : '') + r.text;
        }
      });
      if (curCell.length) cells.push(curCell);
      return { html, text, cells };
    };

    for (let pIdx = 0; pIdx < pageRunsList.length; pIdx++) {
      const { runs } = pageRunsList[pIdx];

      // Scanned/image-only PDF page fallback: embed crisp rendered snapshot so user sees full page
      if (runs.length === 0 || includePageImagesFallback) {
        const page = await proxy.getPage(pIdx + 1);
        const vp = page.getViewport({ scale: 1.5 });
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.floor(vp.width));
        canvas.height = Math.max(1, Math.floor(vp.height));
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          await page.render({ canvasContext: ctx, viewport: vp, canvas }).promise;
          const imgUrl = canvas.toDataURL('image/png');
          htmlPages.push(`<p><img src="${imgUrl}" alt="Page ${pIdx + 1}" style="max-width:100%;height:auto;border:1px solid #e2e8f0;border-radius:4px;" /></p>`);
          plainParts.push(`[Page ${pIdx + 1}: Rendered image]`);
          continue;
        }
      }

      // Group runs into horizontal lines sorted top -> bottom
      const sortedRuns = [...runs].sort((a, b) => b.y - a.y || a.x - b.x);
      const lines: PdfLine[] = [];
      for (const r of sortedRuns) {
        const last = lines[lines.length - 1];
        if (last && Math.abs(last.y - r.y) <= Math.max(3, r.fontSize * 0.45)) {
          last.runs.push(r);
          last.fontSize = Math.max(last.fontSize, r.fontSize);
        } else {
          lines.push({ y: r.y, fontSize: r.fontSize, runs: [r] });
        }
      }

      const blocks: string[] = [];
      const pagePlain: string[] = [];
      let i = 0;

      while (i < lines.length) {
        const line = lines[i];
        const joined = joinLineRuns(line.runs);
        const trimmed = joined.text.trim();
        if (!trimmed) {
          i++;
          continue;
        }
        pagePlain.push(trimmed);

        // Table detection: 2+ consecutive lines with >= 2 widely spaced columns
        if (joined.cells.length >= 2) {
          const tableRows: string[][] = [];
          let j = i;
          while (j < lines.length) {
            const rowJoin = joinLineRuns(lines[j].runs);
            if (rowJoin.cells.length >= 2) {
              tableRows.push(rowJoin.cells.map((c) => c.map(formatRunHtml).join(' ').trim()));
              j++;
            } else {
              break;
            }
          }
          if (tableRows.length >= 2) {
            const colCount = Math.max(...tableRows.map((r) => r.length));
            const tblHtml = `<table style="width:100%;border-collapse:collapse;margin:10px 0;">${tableRows
              .map((row, rIdx) => {
                const tag = rIdx === 0 ? 'th' : 'td';
                const padded = Array.from({ length: colCount }, (_, ci) => row[ci] || '');
                return `<tr>${padded
                  .map(
                    (cell) =>
                      `<${tag} style="border:1px solid #cbd5e1;padding:6px 8px;text-align:left;${
                        rIdx === 0 ? 'background:#f1f5f9;font-weight:600;' : ''
                      }">${cell}</${tag}>`
                  )
                  .join('')}</tr>`;
              })
              .join('')}</table>`;
            blocks.push(tblHtml);
            i = j;
            continue;
          }
        }

        // Heading detection
        const ratio = line.fontSize / bodyFontSize;
        if (ratio >= 1.55) {
          blocks.push(`<h1>${joined.html}</h1>`);
          i++;
          continue;
        }
        if (ratio >= 1.28) {
          blocks.push(`<h2>${joined.html}</h2>`);
          i++;
          continue;
        }
        if (ratio >= 1.12 && line.runs.every((r) => r.bold) && trimmed.length < 90) {
          blocks.push(`<h3>${joined.html}</h3>`);
          i++;
          continue;
        }

        // Bullet list detection
        if (/^[•▪◦●○\-–*]\s+/.test(trimmed)) {
          const items: string[] = [];
          while (i < lines.length) {
            const lj = joinLineRuns(lines[i].runs);
            if (/^[•▪◦●○\-–*]\s+/.test(lj.text.trim())) {
              items.push(`<li>${lj.html.replace(/^[•▪◦●○\-–*]\s+/, '')}</li>`);
              i++;
            } else {
              break;
            }
          }
          blocks.push(`<ul>${items.join('')}</ul>`);
          continue;
        }

        // Numbered list detection
        if (/^\d+[.)]\s+/.test(trimmed)) {
          const items: string[] = [];
          while (i < lines.length) {
            const lj = joinLineRuns(lines[i].runs);
            if (/^\d+[.)]\s+/.test(lj.text.trim())) {
              items.push(`<li>${lj.html.replace(/^\d+[.)]\s+/, '')}</li>`);
              i++;
            } else {
              break;
            }
          }
          blocks.push(`<ol>${items.join('')}</ol>`);
          continue;
        }

        // Flowing paragraph merging for tightly spaced lines
        const paraParts: string[] = [joined.html];
        let prevY = line.y;
        i++;
        while (i < lines.length) {
          const next = lines[i];
          const gapY = prevY - next.y;
          const nextRatio = next.fontSize / bodyFontSize;
          const nextJoined = joinLineRuns(next.runs);
          const nextTrim = nextJoined.text.trim();
          const shouldBreak =
            gapY > Math.max(18, line.fontSize * 1.75) ||
            gapY < 0 ||
            nextRatio >= 1.15 ||
            nextJoined.cells.length >= 2 ||
            /^[•▪◦●○\-–*]\s+/.test(nextTrim) ||
            /^\d+[.)]\s+/.test(nextTrim);
          if (shouldBreak) break;
          paraParts.push(nextJoined.html);
          prevY = next.y;
          i++;
        }
        blocks.push(`<p>${paraParts.join(' ')}</p>`);
      }

      htmlPages.push(blocks.join('') || '<p></p>');
      plainParts.push(pagePlain.join('\n'));
    }

    let html = '<p></p>';
    if (htmlPages.length > 0) {
      html = htmlPages
        .map((pageHtml, idx) => {
          const safePageHtml = pageHtml || '<p></p>';
          if (idx === 0 || !includePageBreaks) return safePageHtml;
          return `<div data-word-page-break="true">Page ${idx + 1}</div>${safePageHtml}`;
        })
        .join('');
    }
    return {
      html,
      pageCount: proxy.numPages,
      plainText: plainParts.join('\n\n'),
      wordData: {
        html,
        orientation: isLandscape ? 'landscape' : 'portrait',
        pageSize: 'A4',
      },
    };
  } finally {
    void proxy.cleanup();
    void task.destroy();
  }
}

function hexToRgbTuple(hex?: string, fallback: [number, number, number] = [0.06, 0.24, 0.56]) {
  if (!hex || !hex.startsWith('#') || (hex.length !== 7 && hex.length !== 4)) {
    return rgb(fallback[0], fallback[1], fallback[2]);
  }
  const clean =
    hex.length === 4
      ? hex[1] + hex[1] + hex[2] + hex[2] + hex[3] + hex[3]
      : hex.slice(1);
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  if (Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b)) {
    return rgb(fallback[0], fallback[1], fallback[2]);
  }
  return rgb(r, g, b);
}

export async function exportAnnotatedPdf(docData: PdfDocData, pageOrder?: number[]): Promise<Uint8Array> {
  let pdf: PDFDocument;
  if (docData.base64Pdf) {
    const src = await PDFDocument.load(base64ToUint8(docData.base64Pdf), { ignoreEncryption: true });
    if (pageOrder && pageOrder.length) {
      pdf = await PDFDocument.create();
      const copied = await pdf.copyPages(src, pageOrder);
      copied.forEach((p) => pdf.addPage(p));
    } else {
      pdf = src;
    }
  } else {
    pdf = await PDFDocument.create();
    for (let i = 0; i < Math.max(1, docData.pageCount); i++) {
      pdf.addPage([595.28, 841.89]);
    }
  }

  const font = await pdf.embedFont(StandardFonts.HelveticaBold);
  const regular = await pdf.embedFont(StandardFonts.Helvetica);
  const pages = pdf.getPages();
  const wmText = docData.watermarkOptions?.text || docData.watermarkText || '';
  const wmOpacity = docData.watermarkOptions?.opacity ?? 0.25;
  const wmSize = docData.watermarkOptions?.fontSize ?? 44;
  const wmAngle = docData.watermarkOptions?.angle ?? 35;
  const wmColor = hexToRgbTuple(docData.watermarkOptions?.color, [0.55, 0.58, 0.65]);

  for (let idx = 0; idx < pages.length; idx++) {
    const origIdx = pageOrder && pageOrder.length ? pageOrder[idx] : idx;
    const page = pages[idx];
    const { width, height } = page.getSize();
    const rot = docData.rotations[origIdx] || 0;
    if (rot) page.setRotation(degrees((page.getRotation().angle + rot) % 360));

    if (wmText) {
      const safeWm = wmText.replace(/[^\x20-\x7E]/g, '');
      const tw = font.widthOfTextAtSize(safeWm, wmSize);
      page.drawText(safeWm, {
        x: Math.max(24, (width - tw * Math.cos((wmAngle * Math.PI) / 180)) / 2),
        y: height * 0.45,
        size: wmSize,
        font,
        color: wmColor,
        opacity: wmOpacity,
        rotate: degrees(wmAngle),
      });
    }

    if (docData.pageNumbers?.enabled) {
      const pn = docData.pageNumbers;
      const numVal = pn.startNumber + idx;
      const label =
        pn.format === 'page-x'
          ? `Page ${numVal}`
          : pn.format === 'x-of-n'
          ? `${numVal} / ${pages.length + pn.startNumber - 1}`
          : `${numVal}`;
      const lw = regular.widthOfTextAtSize(label, pn.fontSize);
      const px =
        pn.position === 'bottom-left'
          ? 36
          : pn.position === 'bottom-right' || pn.position === 'top-right'
          ? width - lw - 36
          : (width - lw) / 2;
      const py = pn.position === 'top-right' ? height - 28 : 22;
      page.drawText(label, {
        x: px,
        y: py,
        size: pn.fontSize,
        font: regular,
        color: rgb(0.32, 0.36, 0.42),
      });
    }

    const pageAnns: PdfAnnotation[] = docData.annotations.filter((a) => a.pageIndex === origIdx);
    for (const ann of pageAnns) {
      const px = (ann.x / 100) * width;
      const py = height - (ann.y / 100) * height;
      if (ann.type === 'highlight') {
        const w = ((ann.width || 24) / 100) * width;
        const h = ((ann.height || 2.8) / 100) * height;
        page.drawRectangle({
          x: px,
          y: py - h,
          width: w,
          height: h,
          color: hexToRgbTuple(ann.color, [1, 0.92, 0.35]),
          opacity: 0.42,
        });
      } else if (ann.type === 'draw' && ann.points && ann.points.length > 1) {
        const strokeColor = hexToRgbTuple(ann.color, [0.85, 0.12, 0.15]);
        for (let i = 1; i < ann.points.length; i++) {
          const p1 = ann.points[i - 1];
          const p2 = ann.points[i];
          page.drawLine({
            start: { x: (p1.x / 100) * width, y: height - (p1.y / 100) * height },
            end: { x: (p2.x / 100) * width, y: height - (p2.y / 100) * height },
            thickness: 2,
            color: strokeColor,
          });
        }
      } else if (ann.type === 'text' || ann.type === 'note') {
        const sz = ann.fontSize || 12;
        page.drawText((ann.text || 'Note').replace(/[^\x20-\x7E]/g, ''), {
          x: px,
          y: py - sz,
          size: sz,
          font,
          color:
            ann.type === 'note'
              ? rgb(0.75, 0.22, 0.12)
              : hexToRgbTuple(ann.color, [0.06, 0.24, 0.56]),
        });
      } else if (ann.type === 'signature' && ann.dataUrl) {
        try {
          const pngBytes = await fetch(ann.dataUrl).then((r) => r.arrayBuffer());
          const pngImg = await pdf.embedPng(pngBytes);
          const sw = ((ann.width || 24) / 100) * width;
          const sh = ((ann.height || 7) / 100) * height;
          page.drawImage(pngImg, {
            x: px,
            y: py - sh,
            width: sw,
            height: sh,
          });
        } catch {
          page.drawText('[Signed]', { x: px, y: py - 12, size: 11, font, color: rgb(0.05, 0.3, 0.6) });
        }
      }
    }
  }

  return pdf.save();
}
