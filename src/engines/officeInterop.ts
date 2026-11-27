import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { PDFDocument, StandardFonts, rgb, degrees } from 'pdf-lib';
import type {
  PresentationData,
  SlideData,
  SlideElement,
  SpreadsheetData,
  SheetData,
  WordDocData,
  CellData,
} from '../types/office';
import { colIndexToLetter, evaluateWorkbook, formatCellDisplay, formatCellRef, parseCellRef } from './formulaEngine';

function escapeXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ============================================================================
// WORD IMPORT / EXPORT (DOCX, ODT, RTF, TXT, PDF)
// ============================================================================

export async function importWordFile(file: File): Promise<{ title: string; data: Partial<WordDocData>; warnings: string[] }> {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  const baseTitle = file.name.replace(/\.[^.]+$/, '');
  const warnings: string[] = [];

  if (ext === 'txt') {
    const text = await file.text();
    const html = text
      .split(/\r?\n\r?\n/)
      .map((p) => `<p>${escapeXml(p).replace(/\r?\n/g, '<br/>')}</p>`)
      .join('');
    return { title: baseTitle, data: { html }, warnings };
  }

  if (ext === 'rtf') {
    const raw = await file.text();
    // Clean basic RTF control words and groups into paragraphs
    const stripped = raw
      .replace(/\\par[d]?/g, '\n')
      .replace(/\\tab/g, '    ')
      .replace(/\\'[0-9a-fA-F]{2}/g, '')
      .replace(/\\[a-z]+-?\d* ?/g, '')
      .replace(/[{}]/g, '')
      .trim();
    const html = stripped
      .split(/\n+/)
      .filter(Boolean)
      .map((line) => `<p>${escapeXml(line.trim())}</p>`)
      .join('');
    warnings.push('Imported RTF text structure; complex embedded objects are simplified.');
    return { title: baseTitle, data: { html: html || '<p></p>' }, warnings };
  }

  if (ext === 'odt') {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const contentXml = await zip.file('content.xml')?.async('string');
    if (!contentXml) throw new Error('Invalid ODT archive: missing content.xml');
    const doc = new DOMParser().parseFromString(contentXml, 'application/xml');
    const nodes = Array.from(doc.getElementsByTagNameNS('*', 'p'));
    const headings = Array.from(doc.getElementsByTagNameNS('*', 'h'));
    const htmlParts: string[] = [];
    for (const h of headings) {
      htmlParts.push(`<h2>${escapeXml(h.textContent || '')}</h2>`);
    }
    for (const p of nodes) {
      if (p.textContent?.trim()) htmlParts.push(`<p>${escapeXml(p.textContent)}</p>`);
    }
    return { title: baseTitle, data: { html: htmlParts.join('') || '<p></p>' }, warnings };
  }

  if (ext === 'docx') {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const docXml = await zip.file('word/document.xml')?.async('string');
    if (!docXml) throw new Error('Invalid DOCX archive: missing word/document.xml');
    const xml = new DOMParser().parseFromString(docXml, 'application/xml');
    const body = xml.getElementsByTagNameNS('*', 'body')[0];
    if (!body) return { title: baseTitle, data: { html: '<p></p>' }, warnings };

    const htmlParts: string[] = [];
    for (const child of Array.from(body.children)) {
      const local = child.localName;
      if (local === 'p') {
        const pPr = child.getElementsByTagNameNS('*', 'pPr')[0];
        const pStyle = pPr?.getElementsByTagNameNS('*', 'pStyle')[0]?.getAttribute('w:val') ||
          pPr?.getElementsByTagNameNS('*', 'pStyle')[0]?.getAttribute('val') || '';
        const jc = pPr?.getElementsByTagNameNS('*', 'jc')[0]?.getAttribute('w:val') ||
          pPr?.getElementsByTagNameNS('*', 'jc')[0]?.getAttribute('val') || '';
        const alignStyle = jc ? ` style="text-align:${jc === 'both' ? 'justify' : jc}"` : '';

        const runs = Array.from(child.getElementsByTagNameNS('*', 'r'));
        let inner = '';
        for (const r of runs) {
          const rPr = r.getElementsByTagNameNS('*', 'rPr')[0];
          const tNodes = Array.from(r.getElementsByTagNameNS('*', 't'));
          let txt = tNodes.map((n) => escapeXml(n.textContent || '')).join('');
          if (!txt) continue;
          if (rPr) {
            if (rPr.getElementsByTagNameNS('*', 'b').length) txt = `<strong>${txt}</strong>`;
            if (rPr.getElementsByTagNameNS('*', 'i').length) txt = `<em>${txt}</em>`;
            if (rPr.getElementsByTagNameNS('*', 'u').length) txt = `<u>${txt}</u>`;
            if (rPr.getElementsByTagNameNS('*', 'strike').length) txt = `<s>${txt}</s>`;
            const colorEl = rPr.getElementsByTagNameNS('*', 'color')[0];
            const colVal = colorEl?.getAttribute('w:val') || colorEl?.getAttribute('val');
            if (colVal && colVal !== 'auto') txt = `<span style="color:#${colVal}">${txt}</span>`;
          }
          inner += txt;
        }
        if (/Heading1|Title/i.test(pStyle)) htmlParts.push(`<h1${alignStyle}>${inner || '<br/>'}</h1>`);
        else if (/Heading2|Subtitle/i.test(pStyle)) htmlParts.push(`<h2${alignStyle}>${inner || '<br/>'}</h2>`);
        else if (/Heading3/i.test(pStyle)) htmlParts.push(`<h3${alignStyle}>${inner || '<br/>'}</h3>`);
        else htmlParts.push(`<p${alignStyle}>${inner || '<br/>'}</p>`);
      } else if (local === 'tbl') {
        const trs = Array.from(child.getElementsByTagNameNS('*', 'tr'));
        let tblHtml = '<table style="width:100%;border-collapse:collapse;margin:12px 0;">';
        for (const tr of trs) {
          tblHtml += '<tr>';
          const tcs = Array.from(tr.getElementsByTagNameNS('*', 'tc'));
          for (const tc of tcs) {
            tblHtml += `<td style="border:1px solid #cbd5e1;padding:6px 10px;">${escapeXml(tc.textContent || '')}</td>`;
          }
          tblHtml += '</tr>';
        }
        tblHtml += '</table>';
        htmlParts.push(tblHtml);
      }
    }
    return { title: baseTitle, data: { html: htmlParts.join('') || '<p></p>' }, warnings };
  }

  throw new Error(`Unsupported Word format: .${ext}`);
}

export async function exportWordDocx(title: string, data: WordDocData): Promise<void> {
  const container = document.createElement('div');
  container.innerHTML = data.html || '<p></p>';

  const paragraphsXml: string[] = [];
  for (const el of Array.from(container.children)) {
    const tag = el.tagName.toLowerCase();
    if (tag === 'table') {
      const rows = Array.from(el.querySelectorAll('tr'));
      let tbl = '<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr>';
      for (const tr of rows) {
        tbl += '<w:tr>';
        for (const td of Array.from(tr.children)) {
          tbl += `<w:tc><w:p><w:r><w:t xml:space="preserve">${escapeXml(td.textContent || '')}</w:t></w:r></w:p></w:tc>`;
        }
        tbl += '</w:tr>';
      }
      tbl += '</w:tbl>';
      paragraphsXml.push(tbl);
      continue;
    }
    const styleVal = tag === 'h1' ? 'Heading1' : tag === 'h2' ? 'Heading2' : tag === 'h3' ? 'Heading3' : '';
    const pStyle = styleVal ? `<w:pStyle w:val="${styleVal}"/>` : '';
    const align = (el as HTMLElement).style?.textAlign;
    const jc = align ? `<w:jc w:val="${align === 'justify' ? 'both' : align}"/>` : '';
    const runsXml = buildDocxRuns(el);
    paragraphsXml.push(`<w:p><w:pPr>${pStyle}${jc}</w:pPr>${runsXml}</w:p>`);
  }

  if (paragraphsXml.length === 0) {
    paragraphsXml.push(`<w:p><w:r><w:t xml:space="preserve">${escapeXml(container.textContent || '')}</w:t></w:r></w:p>`);
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${paragraphsXml.join('\n    ')}
    <w:sectPr>
      <w:pgSz w:w="${data.orientation === 'landscape' ? 15840 : 12240}" w:h="${data.orientation === 'landscape' ? 12240 : 15840}"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>
</w:styles>`;

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const wordRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypes);
  zip.file('_rels/.rels', rels);
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/_rels/document.xml.rels', wordRels);

  const blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  downloadBlob(blob, `${title || 'Document'}.docx`);
}

function buildDocxRuns(node: Node, fmt: { b?: boolean; i?: boolean; u?: boolean; s?: boolean } = {}): string {
  if (node.nodeType === Node.TEXT_NODE) {
    const txt = node.textContent || '';
    if (!txt) return '';
    const rPr = [
      fmt.b ? '<w:b/>' : '',
      fmt.i ? '<w:i/>' : '',
      fmt.u ? '<w:u w:val="single"/>' : '',
      fmt.s ? '<w:strike/>' : '',
    ].join('');
    return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeXml(txt)}</w:t></w:r>`;
  }
  if (node.nodeType === Node.ELEMENT_NODE) {
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();
    const nextFmt = {
      b: fmt.b || tag === 'b' || tag === 'strong' || el.style?.fontWeight === 'bold' || el.style?.fontWeight === '700',
      i: fmt.i || tag === 'i' || tag === 'em' || el.style?.fontStyle === 'italic',
      u: fmt.u || tag === 'u' || el.style?.textDecoration?.includes('underline'),
      s: fmt.s || tag === 's' || tag === 'strike' || el.style?.textDecoration?.includes('line-through'),
    };
    return Array.from(el.childNodes).map((c) => buildDocxRuns(c, nextFmt)).join('');
  }
  return '';
}

export async function exportWordOdt(title: string, data: WordDocData): Promise<void> {
  const container = document.createElement('div');
  container.innerHTML = data.html || '<p></p>';
  const bodyLines = Array.from(container.children)
    .map((el) => {
      const tag = el.tagName.toLowerCase();
      if (tag.startsWith('h')) return `<text:h text:outline-level="${tag[1] || '1'}">${escapeXml(el.textContent || '')}</text:h>`;
      return `<text:p>${escapeXml(el.textContent || '')}</text:p>`;
    })
    .join('\n');

  const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2">
  <office:body><office:text>${bodyLines || `<text:p>${escapeXml(container.textContent || '')}</text:p>`}</office:text></office:body>
</office:document-content>`;

  const manifestXml = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text');
  zip.file('content.xml', contentXml);
  zip.file('META-INF/manifest.xml', manifestXml);
  const blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.oasis.opendocument.text' });
  downloadBlob(blob, `${title || 'Document'}.odt`);
}

export function exportWordRtf(title: string, data: WordDocData): void {
  const div = document.createElement('div');
  div.innerHTML = data.html;
  const paras = Array.from(div.querySelectorAll('p,h1,h2,h3,li')).map((el) => el.textContent || '');
  const lines = (paras.length ? paras : [div.textContent || '']).map((l) => `${l.replace(/[\\{}]/g, '')}\\par`);
  const rtf = `{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Segoe UI;}}\\fs22\n${lines.join('\n')}\n}`;
  downloadBlob(new Blob([rtf], { type: 'application/rtf' }), `${title || 'Document'}.rtf`);
}

export function exportWordTxt(title: string, data: WordDocData): void {
  const div = document.createElement('div');
  div.innerHTML = data.html;
  const text = div.innerText || div.textContent || '';
  downloadBlob(new Blob([text], { type: 'text/plain;charset=utf-8' }), `${title || 'Document'}.txt`);
}

export async function exportWordPdf(title: string, data: WordDocData): Promise<void> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const boldFont = await pdf.embedFont(StandardFonts.HelveticaBold);

  const sizes: Record<string, [number, number]> = {
    A4: [595.28, 841.89],
    Letter: [612, 792],
    Legal: [612, 1008],
    Custom: [595.28, 841.89],
  };
  let [w, h] = sizes[data.pageSize] || sizes.A4;
  if (data.orientation === 'landscape') [w, h] = [h, w];

  const marginX = (data.marginsMm.left / 25.4) * 72;
  const marginTop = (data.marginsMm.top / 25.4) * 72;
  const marginBottom = (data.marginsMm.bottom / 25.4) * 72;
  const maxWidth = Math.max(200, w - marginX * 2);

  const div = document.createElement('div');
  div.innerHTML = data.html || '<p></p>';
  const blocks = Array.from(div.children).length
    ? Array.from(div.children).map((el) => ({
        tag: el.tagName.toLowerCase(),
        text: (el.textContent || '').replace(/[^\x20-\x7E\n]/g, ' '),
      }))
    : [{ tag: 'p', text: (div.textContent || '').replace(/[^\x20-\x7E\n]/g, ' ') }];

  let page = pdf.addPage([w, h]);
  let y = h - marginTop;
  let pageNum = 1;

  const drawChrome = (pg: typeof page, num: number) => {
    if (data.watermarkText) {
      pg.drawText(data.watermarkText.replace(/[^\x20-\x7E]/g, ''), {
        x: w * 0.22,
        y: h * 0.45,
        size: 46,
        font: boldFont,
        color: rgb(0.86, 0.88, 0.91),
        rotate: degrees(35),
      });
    }
    if (data.headerText) {
      pg.drawText(data.headerText.replace(/[^\x20-\x7E]/g, ''), {
        x: marginX,
        y: h - 26,
        size: 9,
        font,
        color: rgb(0.45, 0.48, 0.54),
      });
    }
    if (data.footerText || data.showPageNumbers) {
      const fTxt = [data.footerText, data.showPageNumbers ? `Page ${num}` : ''].filter(Boolean).join('   |   ');
      pg.drawText(fTxt.replace(/[^\x20-\x7E]/g, ''), {
        x: marginX,
        y: 22,
        size: 9,
        font,
        color: rgb(0.45, 0.48, 0.54),
      });
    }
  };
  drawChrome(page, pageNum);

  for (const blk of blocks) {
    const isHeading = blk.tag === 'h1' || blk.tag === 'h2' || blk.tag === 'h3';
    const fontSize = blk.tag === 'h1' ? 18 : blk.tag === 'h2' ? 14 : blk.tag === 'h3' ? 12 : 10.5;
    const activeFont = isHeading ? boldFont : font;
    const words = blk.text.split(/\s+/).filter(Boolean);
    const lines: string[] = [];
    let current = '';
    for (const word of words) {
      const candidate = current ? `${current} ${word}` : word;
      if (activeFont.widthOfTextAtSize(candidate, fontSize) > maxWidth) {
        if (current) lines.push(current);
        current = word;
      } else {
        current = candidate;
      }
    }
    if (current) lines.push(current);
    if (lines.length === 0) lines.push('');

    for (const line of lines) {
      if (y < marginBottom + 24) {
        page = pdf.addPage([w, h]);
        pageNum++;
        drawChrome(page, pageNum);
        y = h - marginTop;
      }
      if (line) {
        page.drawText(line, {
          x: marginX,
          y,
          size: fontSize,
          font: activeFont,
          color: rgb(0.1, 0.12, 0.16),
        });
      }
      y -= fontSize * (data.lineSpacing || 1.35) + 2;
    }
    y -= isHeading ? 6 : 4;
  }

  const bytes = await pdf.save();
  downloadBlob(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), `${title || 'Document'}.pdf`);
}

// ============================================================================
// SPREADSHEET IMPORT / EXPORT (XLSX, XLS, CSV, TSV, ODS, JSON, PDF)
// ============================================================================

export async function importSpreadsheetFile(file: File): Promise<{ title: string; data: SpreadsheetData; warnings: string[] }> {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  const title = file.name.replace(/\.[^.]+$/, '');
  const warnings: string[] = [];

  if (ext === 'json') {
    const parsed = JSON.parse(await file.text());
    if (Array.isArray(parsed)) {
      const cells: Record<string, CellData> = {};
      const keys = parsed.length ? Object.keys(parsed[0]) : [];
      keys.forEach((k, c) => {
        cells[formatCellRef(0, c)] = { raw: k, style: { bold: true, bgColor: '#f1f5f9' } };
      });
      parsed.forEach((row, r) => {
        keys.forEach((k, c) => {
          cells[formatCellRef(r + 1, c)] = { raw: String(row[k] ?? '') };
        });
      });
      const sheet: SheetData = {
        id: 'sheet-1',
        name: 'Sheet1',
        cells,
        colWidths: {},
        rowHeights: {},
        hiddenRows: [],
        hiddenCols: [],
        freezeRow: 1,
        freezeCol: 0,
        merges: [],
        conditionalRules: [],
        charts: [],
        protected: false,
        rowCount: Math.max(80, parsed.length + 20),
        colCount: Math.max(26, keys.length + 5),
      };
      return { title, data: { sheets: [sheet], activeSheetId: sheet.id, namedRanges: {}, workbookProtected: false, scenarios: [] }, warnings };
    }
    if (parsed?.sheets) return { title, data: parsed as SpreadsheetData, warnings };
  }

  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellFormula: true, cellStyles: true });
  const sheets: SheetData[] = wb.SheetNames.map((name, idx) => {
    const ws = wb.Sheets[name];
    const cells: Record<string, CellData> = {};
    let maxR = 60;
    let maxC = 26;
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue;
      const cell = ws[addr];
      const parsedRef = parseCellRef(addr);
      if (parsedRef) {
        maxR = Math.max(maxR, parsedRef.row + 15);
        maxC = Math.max(maxC, parsedRef.col + 5);
      }
      const raw = cell.f ? `=${cell.f}` : cell.v !== undefined && cell.v !== null ? String(cell.v) : '';
      cells[addr.toUpperCase()] = { raw };
    }
    return {
      id: `sheet-${idx + 1}`,
      name,
      cells,
      colWidths: {},
      rowHeights: {},
      hiddenRows: [],
      hiddenCols: [],
      freezeRow: 0,
      freezeCol: 0,
      merges: (ws['!merges'] || []).map((m) => ({
        startRow: m.s.r,
        startCol: m.s.c,
        endRow: m.e.r,
        endCol: m.e.c,
      })),
      conditionalRules: [],
      charts: [],
      protected: false,
      rowCount: maxR,
      colCount: maxC,
    };
  });

  if (sheets.length === 0) {
    throw new Error('No worksheets found in file.');
  }

  return {
    title,
    data: {
      sheets,
      activeSheetId: sheets[0].id,
      namedRanges: {},
      workbookProtected: false,
      scenarios: [],
    },
    warnings,
  };
}

export function exportSpreadsheetFile(
  title: string,
  data: SpreadsheetData,
  format: 'xlsx' | 'ods' | 'csv' | 'tsv' | 'json'
): void {
  const evaluated = evaluateWorkbook(data.sheets, data.namedRanges);

  if (format === 'json') {
    const active = data.sheets.find((s) => s.id === data.activeSheetId) || data.sheets[0];
    const rows: Record<string, unknown>[] = [];
    const headers: string[] = [];
    for (let c = 0; c < active.colCount; c++) {
      const h = evaluated.values[active.id]?.[formatCellRef(0, c)];
      if (h !== null && h !== undefined && h !== '') headers[c] = String(h);
    }
    for (let r = 1; r < active.rowCount; r++) {
      const obj: Record<string, unknown> = {};
      let hasData = false;
      for (let c = 0; c < headers.length; c++) {
        if (!headers[c]) continue;
        const v = evaluated.values[active.id]?.[formatCellRef(r, c)] ?? evaluated.spills[active.id]?.[formatCellRef(r, c)];
        if (v !== null && v !== undefined && v !== '') {
          obj[headers[c]] = v;
          hasData = true;
        }
      }
      if (hasData) rows.push(obj);
    }
    downloadBlob(new Blob([JSON.stringify(rows, null, 2)], { type: 'application/json' }), `${title || 'Workbook'}.json`);
    return;
  }

  const wb = XLSX.utils.book_new();
  for (const sheet of data.sheets) {
    const ws: XLSX.WorkSheet = {};
    let maxR = 0;
    let maxC = 0;
    const allRefs = new Set([
      ...Object.keys(sheet.cells),
      ...Object.keys(evaluated.spills[sheet.id] || {}),
    ]);
    for (const ref of allRefs) {
      const pos = parseCellRef(ref);
      if (!pos) continue;
      maxR = Math.max(maxR, pos.row);
      maxC = Math.max(maxC, pos.col);
      const cell = sheet.cells[ref];
      const val = evaluated.values[sheet.id]?.[ref] ?? evaluated.spills[sheet.id]?.[ref] ?? null;
      const xlsxCell: XLSX.CellObject = {
        t: typeof val === 'number' ? 'n' : typeof val === 'boolean' ? 'b' : 's',
        v: val === null ? '' : val,
      };
      if (cell?.raw?.startsWith('=')) {
        xlsxCell.f = cell.raw.slice(1);
      }
      ws[ref] = xlsxCell;
    }
    ws['!ref'] = `A1:${colIndexToLetter(maxC)}${maxR + 1}`;
    if (sheet.merges.length) {
      ws['!merges'] = sheet.merges.map((m) => ({
        s: { r: m.startRow, c: m.startCol },
        e: { r: m.endRow, c: m.endCol },
      }));
    }
    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31));
  }

  if (format === 'csv' || format === 'tsv') {
    const active = data.sheets.find((s) => s.id === data.activeSheetId) || data.sheets[0];
    const ws = wb.Sheets[active.name.slice(0, 31)];
    const csv = XLSX.utils.sheet_to_csv(ws, { FS: format === 'tsv' ? '\t' : ',' });
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `${title || 'Sheet'}.${format}`);
    return;
  }

  const out = XLSX.write(wb, { bookType: format, type: 'array' });
  const mime =
    format === 'ods'
      ? 'application/vnd.oasis.opendocument.spreadsheet'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  downloadBlob(new Blob([out], { type: mime }), `${title || 'Workbook'}.${format}`);
}

export async function exportSpreadsheetPdf(title: string, data: SpreadsheetData): Promise<void> {
  const active = data.sheets.find((s) => s.id === data.activeSheetId) || data.sheets[0];
  const evaluated = evaluateWorkbook(data.sheets, data.namedRanges);
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const page = pdf.addPage([841.89, 595.28]); // A4 Landscape

  page.drawText(`${title} — ${active.name}`.replace(/[^\x20-\x7E]/g, ''), {
    x: 36,
    y: 556,
    size: 14,
    font: bold,
    color: rgb(0.08, 0.1, 0.14),
  });

  // Find populated bounds up to 24 rows x 10 cols per page
  const maxCols = 10;
  const maxRows = 24;
  const colW = 76;
  const rowH = 19;
  const startX = 36;
  let y = 524;

  for (let r = 0; r < maxRows; r++) {
    for (let c = 0; c < maxCols; c++) {
      const ref = formatCellRef(r, c);
      const cell = active.cells[ref];
      const val = evaluated.values[active.id]?.[ref] ?? evaluated.spills[active.id]?.[ref] ?? null;
      const txt = formatCellDisplay(val, cell?.style).replace(/[^\x20-\x7E]/g, '').slice(0, 12);
      const x = startX + c * colW;
      page.drawRectangle({
        x,
        y: y - rowH + 4,
        width: colW,
        height: rowH,
        borderColor: rgb(0.82, 0.85, 0.89),
        borderWidth: 0.5,
        color: r === 0 ? rgb(0.94, 0.96, 0.98) : undefined,
      });
      if (txt) {
        page.drawText(txt, {
          x: x + 4,
          y: y - 10,
          size: 8.5,
          font: r === 0 || cell?.style?.bold ? bold : font,
          color: rgb(0.12, 0.15, 0.2),
        });
      }
    }
    y -= rowH;
  }

  const bytes = await pdf.save();
  downloadBlob(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), `${title || 'Workbook'}.pdf`);
}

// ============================================================================
// PRESENTATION IMPORT / EXPORT (PPTX, ODP, PDF, PNG)
// ============================================================================

export async function importPresentationFile(file: File): Promise<{ title: string; data: PresentationData; warnings: string[] }> {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  const title = file.name.replace(/\.[^.]+$/, '');
  const warnings: string[] = [];

  if (ext === 'pptx') {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const slideFiles = Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => {
        const na = parseInt(a.match(/\d+/)?.[0] || '0', 10);
        const nb = parseInt(b.match(/\d+/)?.[0] || '0', 10);
        return na - nb;
      });

    const slides: SlideData[] = [];
    for (let i = 0; i < slideFiles.length; i++) {
      const xmlStr = await zip.file(slideFiles[i])?.async('string');
      if (!xmlStr) continue;
      const doc = new DOMParser().parseFromString(xmlStr, 'application/xml');
      const spNodes = Array.from(doc.getElementsByTagNameNS('*', 'sp'));
      const elements: SlideElement[] = [];
      let yCursor = 56;
      spNodes.forEach((sp, idx) => {
        const texts = Array.from(sp.getElementsByTagNameNS('*', 't')).map((t) => t.textContent || '').join(' ').trim();
        if (!texts) return;
        const isTitle = idx === 0;
        elements.push({
          id: `imp-${i}-${idx}`,
          type: 'text',
          x: 64,
          y: isTitle ? 48 : yCursor,
          width: 832,
          height: isTitle ? 72 : 120,
          zIndex: idx + 1,
          text: texts,
          fontSize: isTitle ? 32 : 18,
          fontWeight: isTitle ? 'bold' : 'normal',
          textColor: '#0f172a',
          textAlign: 'left',
        });
        if (!isTitle) yCursor += 128;
      });

      const notesPath = `ppt/notesSlides/notesSlide${i + 1}.xml`;
      let notes = '';
      if (zip.file(notesPath)) {
        const nXml = await zip.file(notesPath)?.async('string');
        if (nXml) {
          const nDoc = new DOMParser().parseFromString(nXml, 'application/xml');
          notes = Array.from(nDoc.getElementsByTagNameNS('*', 't')).map((t) => t.textContent || '').join(' ').trim();
        }
      }

      slides.push({
        id: `slide-${i + 1}`,
        layout: i === 0 ? 'title' : 'title-content',
        background: '#ffffff',
        transition: 'fade',
        transitionDurationMs: 400,
        notes,
        elements,
      });
    }

    if (!slides.length) throw new Error('No slides found in PPTX file.');
    return {
      title,
      data: {
        slides,
        themeName: 'Imported Clean',
        masterTitleColor: '#0f172a',
        masterBodyColor: '#334155',
        masterBg: '#ffffff',
        showGrid: false,
        showGuides: true,
        showRuler: false,
      },
      warnings,
    };
  }

  if (ext === 'odp') {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const contentXml = await zip.file('content.xml')?.async('string');
    if (!contentXml) throw new Error('Invalid ODP archive');
    const doc = new DOMParser().parseFromString(contentXml, 'application/xml');
    const pages = Array.from(doc.getElementsByTagNameNS('*', 'page'));
    const slides: SlideData[] = pages.map((pg, i) => {
      const pTexts = Array.from(pg.getElementsByTagNameNS('*', 'p')).map((p) => p.textContent || '').filter(Boolean);
      return {
        id: `slide-${i + 1}`,
        layout: 'title-content',
        background: '#ffffff',
        transition: 'fade',
        transitionDurationMs: 400,
        notes: '',
        elements: pTexts.map((txt, idx) => ({
          id: `odp-${i}-${idx}`,
          type: 'text',
          x: 64,
          y: 56 + idx * 90,
          width: 832,
          height: 80,
          zIndex: idx + 1,
          text: txt,
          fontSize: idx === 0 ? 30 : 18,
          fontWeight: idx === 0 ? 'bold' : 'normal',
          textColor: '#0f172a',
          textAlign: 'left',
        })),
      };
    });
    return {
      title,
      data: {
        slides: slides.length ? slides : [{ id: 's1', layout: 'blank', background: '#ffffff', transition: 'none', transitionDurationMs: 300, notes: '', elements: [] }],
        themeName: 'Imported ODP',
        masterTitleColor: '#0f172a',
        masterBodyColor: '#334155',
        masterBg: '#ffffff',
        showGrid: false,
        showGuides: false,
        showRuler: false,
      },
      warnings,
    };
  }

  throw new Error(`Unsupported presentation format: .${ext}`);
}

export async function exportPresentationPptx(title: string, data: PresentationData): Promise<void> {
  const zip = new JSZip();
  const slideOverrides: string[] = [];
  const presRels: string[] = [];
  const slideIdList: string[] = [];

  data.slides.forEach((slide, idx) => {
    const num = idx + 1;
    slideOverrides.push(
      `<Override PartName="/ppt/slides/slide${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    );
    presRels.push(
      `<Relationship Id="rId${num}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${num}.xml"/>`
    );
    slideIdList.push(`<p:sldId id="${256 + idx}" r:id="rId${num}"/>`);

    const shapesXml = slide.elements
      .map((el, eIdx) => {
        const xEmu = Math.round(el.x * 9525);
        const yEmu = Math.round(el.y * 9525);
        const cxEmu = Math.round(el.width * 9525);
        const cyEmu = Math.round(el.height * 9525);
        const text = escapeXml(el.text || (el.type === 'chart' ? el.chartConfig?.title || 'Chart' : ''));
        const fillHex = (el.fillColor && el.fillColor !== 'transparent' ? el.fillColor : '').replace('#', '');
        const textHex = (el.textColor || '#0f172a').replace('#', '');
        const fontSz = Math.round((el.fontSize || 18) * 100);
        return `<p:sp>
          <p:nvSpPr><p:cNvPr id="${eIdx + 2}" name="Element ${eIdx + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="${xEmu}" y="${yEmu}"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>
            <a:prstGeom prst="${el.shapeKind === 'circle' ? 'ellipse' : 'rect'}"><a:avLst/></a:prstGeom>
            ${fillHex ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>` : '<a:noFill/>'}
          </p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p><a:r><a:rPr lang="en-US" sz="${fontSz}"${el.fontWeight === 'bold' ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${textHex}"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>`;
      })
      .join('\n');

    const bgHex = (slide.background || '#ffffff').replace('#', '');
    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${shapesXml}
    </p:spTree>
  </p:cSld>
</p:sld>`;
    zip.file(`ppt/slides/slide${num}.xml`, slideXml);
  });

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  ${slideOverrides.join('\n  ')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
  );

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>${slideIdList.join('')}</p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`
  );

  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRels.join('\n  ')}
</Relationships>`
  );

  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
  downloadBlob(blob, `${title || 'Presentation'}.pptx`);
}

export async function exportPresentationPdf(title: string, data: PresentationData): Promise<void> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  for (const slide of data.slides) {
    const page = pdf.addPage([960, 540]);
    const bg = hexToRgb(slide.background || '#ffffff');
    page.drawRectangle({ x: 0, y: 0, width: 960, height: 540, color: bg });

    for (const el of slide.elements) {
      const pdfY = 540 - el.y - el.height;
      if (el.fillColor && el.fillColor !== 'transparent') {
        page.drawRectangle({
          x: el.x,
          y: pdfY,
          width: el.width,
          height: el.height,
          color: hexToRgb(el.fillColor),
        });
      }
      if (el.text) {
        const sz = el.fontSize || 18;
        const lines = el.text.replace(/[^\x20-\x7E\n]/g, ' ').split('\n');
        let lineY = 540 - el.y - sz - 6;
        for (const l of lines) {
          page.drawText(l.slice(0, 110), {
            x: el.x + 8,
            y: lineY,
            size: sz,
            font: el.fontWeight === 'bold' ? bold : font,
            color: hexToRgb(el.textColor || '#0f172a'),
          });
          lineY -= sz * 1.3;
        }
      }
    }
  }

  const bytes = await pdf.save();
  downloadBlob(new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), `${title || 'Presentation'}.pdf`);
}

export function exportSlidePng(title: string, slide: SlideData, index: number): void {
  const canvas = document.createElement('canvas');
  canvas.width = 1920;
  canvas.height = 1080;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.scale(2, 2);
  ctx.fillStyle = slide.background || '#ffffff';
  ctx.fillRect(0, 0, 960, 540);

  for (const el of slide.elements) {
    if (el.fillColor && el.fillColor !== 'transparent') {
      ctx.fillStyle = el.fillColor;
      ctx.fillRect(el.x, el.y, el.width, el.height);
    }
    if (el.text) {
      ctx.fillStyle = el.textColor || '#0f172a';
      ctx.font = `${el.fontWeight === 'bold' ? 'bold ' : ''}${el.fontSize || 18}px "Segoe UI", sans-serif`;
      const lines = el.text.split('\n');
      lines.forEach((line, lIdx) => {
        ctx.fillText(line, el.x + 10, el.y + (el.fontSize || 18) + lIdx * ((el.fontSize || 18) * 1.3));
      });
    }
  }

  canvas.toBlob((blob) => {
    if (blob) downloadBlob(blob, `${title || 'Slide'}_Slide_${index + 1}.png`);
  }, 'image/png');
}

function hexToRgb(hex: string) {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return rgb(1, 1, 1);
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  return rgb(Number.isNaN(r) ? 1 : r, Number.isNaN(g) ? 1 : g, Number.isNaN(b) ? 1 : b);
}
