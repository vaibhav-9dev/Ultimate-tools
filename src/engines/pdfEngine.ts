import { PDFDocument, StandardFonts, rgb, degrees } from 'pdf-lib';
import type { PdfAnnotation, PdfDocData } from '../types/office';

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
        ? 'Created locally with Ultimate PDF. Use the toolbar to annotate, sign, reorder, merge, or export.'
        : 'Additional workspace page ready for annotations, stamps, and digital signatures.',
      {
        x: 54,
        y: 740,
        size: 11,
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
  const pages = pdf.getPages();

  for (let idx = 0; idx < pages.length; idx++) {
    const origIdx = pageOrder && pageOrder.length ? pageOrder[idx] : idx;
    const page = pages[idx];
    const { width, height } = page.getSize();
    const rot = docData.rotations[origIdx] || 0;
    if (rot) page.setRotation(degrees((page.getRotation().angle + rot) % 360));

    if (docData.watermarkText) {
      page.drawText(docData.watermarkText.replace(/[^\x20-\x7E]/g, ''), {
        x: width * 0.22,
        y: height * 0.48,
        size: 44,
        font,
        color: rgb(0.84, 0.86, 0.9),
        rotate: degrees(35),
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
