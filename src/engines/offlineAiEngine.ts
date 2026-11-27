import type { ChartType, OfficeDocument, SheetData, SlideData } from '../types/office';
import { colIndexToLetter, evaluateWorkbook, formatCellRef } from './formulaEngine';

// Offline bundled common typo/spelling dictionary & grammar rules
const COMMON_TYPOS: Record<string, string> = {
  teh: 'the',
  recieve: 'receive',
  seperate: 'separate',
  occured: 'occurred',
  definately: 'definitely',
  accomodate: 'accommodate',
  untill: 'until',
  wich: 'which',
  becuase: 'because',
  thier: 'their',
  adress: 'address',
  enviroment: 'environment',
  goverment: 'government',
  langauge: 'language',
  managment: 'management',
  necesary: 'necessary',
  occurence: 'occurrence',
  persistant: 'persistent',
  refered: 'referred',
  sucessful: 'successful',
  tommorow: 'tomorrow',
  writting: 'writing',
  documnet: 'document',
  spreasheet: 'spreadsheet',
  presenation: 'presentation',
};

export interface GrammarIssue {
  id: string;
  kind: 'spelling' | 'grammar' | 'style';
  match: string;
  suggestion: string;
  explanation: string;
}

export function runOfflineSpellAndGrammarCheck(plainText: string): {
  issues: GrammarIssue[];
  wordCount: number;
  charCount: number;
  readingTimeMin: number;
  readabilityScore: number;
} {
  const cleaned = plainText.trim();
  const words = cleaned ? cleaned.split(/\s+/) : [];
  const sentences = cleaned ? cleaned.split(/[.!?]+/).filter((s) => s.trim().length > 0) : [];
  const wordCount = words.length;
  const charCount = plainText.length;
  const readingTimeMin = Math.max(1, Math.ceil(wordCount / 220));

  // Flesch Reading Ease approximation
  const syllables = words.reduce((acc, w) => acc + Math.max(1, (w.toLowerCase().match(/[aeiouy]{1,2}/g) || []).length), 0);
  const avgWordsPerSent = sentences.length ? wordCount / sentences.length : wordCount || 1;
  const avgSyllablesPerWord = wordCount ? syllables / wordCount : 1.4;
  const readabilityScore = Math.max(0, Math.min(100, Math.round(206.835 - 1.015 * avgWordsPerSent - 84.6 * avgSyllablesPerWord)));

  const issues: GrammarIssue[] = [];
  let idx = 0;

  // Check misspelled words
  const seen = new Set<string>();
  for (const rawWord of words) {
    const bare = rawWord.replace(/[^a-zA-Z]/g, '');
    const lower = bare.toLowerCase();
    if (COMMON_TYPOS[lower] && !seen.has(lower)) {
      seen.add(lower);
      issues.push({
        id: `sp-${idx++}`,
        kind: 'spelling',
        match: bare,
        suggestion: COMMON_TYPOS[lower],
        explanation: `Possible spelling error: "${bare}" → "${COMMON_TYPOS[lower]}"`,
      });
    }
  }

  // Repeated consecutive words
  const repeatRegex = /\b([a-zA-Z]+)\s+\1\b/gi;
  let m: RegExpExecArray | null;
  while ((m = repeatRegex.exec(plainText)) !== null) {
    issues.push({
      id: `gr-${idx++}`,
      kind: 'grammar',
      match: m[0],
      suggestion: m[1],
      explanation: `Repeated word "${m[1]}" detected.`,
    });
  }

  // Double spaces or missing capitalization after period
  if (/ {2,}/.test(plainText)) {
    issues.push({
      id: `st-${idx++}`,
      kind: 'style',
      match: '  ',
      suggestion: ' ',
      explanation: 'Multiple consecutive spaces detected; normalize to single spaces.',
    });
  }

  const wordyPhrases: [RegExp, string][] = [
    [/\bin order to\b/gi, 'to'],
    [/\bdue to the fact that\b/gi, 'because'],
    [/\bat this point in time\b/gi, 'now'],
    [/\bin the event that\b/gi, 'if'],
  ];
  for (const [rx, repl] of wordyPhrases) {
    const found = plainText.match(rx);
    if (found) {
      issues.push({
        id: `st-${idx++}`,
        kind: 'style',
        match: found[0],
        suggestion: repl,
        explanation: `Consider concise phrasing: "${found[0]}" → "${repl}"`,
      });
    }
  }

  return { issues, wordCount, charCount, readingTimeMin, readabilityScore };
}

export function summarizeDocumentOffline(plainText: string, maxSentences = 3): string {
  const sentences = plainText
    .replace(/\s+/g, ' ')
    .split(/(?<=[.!?])\s+/)
    .map((s) => s.trim())
    .filter((s) => s.length > 24);

  if (sentences.length <= maxSentences) {
    return sentences.join(' ') || 'Document is currently too short to summarize.';
  }

  const stop = new Set(['the', 'and', 'for', 'that', 'this', 'with', 'from', 'are', 'was', 'were', 'have', 'has', 'had', 'not', 'but', 'into', 'will', 'all']);
  const freq = new Map<string, number>();
  for (const s of sentences) {
    for (const w of s.toLowerCase().match(/[a-z]{3,}/g) || []) {
      if (!stop.has(w)) freq.set(w, (freq.get(w) || 0) + 1);
    }
  }

  const scored = sentences.map((s, idx) => {
    const words = s.toLowerCase().match(/[a-z]{3,}/g) || [];
    const score = words.reduce((sum, w) => sum + (freq.get(w) || 0), 0) / Math.max(4, words.length);
    return { idx, s, score: score + (idx === 0 ? 1.5 : 0) };
  });

  scored.sort((a, b) => b.score - a.score);
  return scored
    .slice(0, maxSentences)
    .sort((a, b) => a.idx - b.idx)
    .map((item) => item.s)
    .join(' ');
}

export function rewriteTextOffline(text: string, mode: 'concise' | 'formal' | 'bullets' | 'grammar-fix'): string {
  let out = text.trim();
  if (!out) return '';

  if (mode === 'grammar-fix') {
    for (const [bad, good] of Object.entries(COMMON_TYPOS)) {
      out = out.replace(new RegExp(`\\b${bad}\\b`, 'gi'), good);
    }
    out = out.replace(/\b([a-zA-Z]+)\s+\1\b/gi, '$1').replace(/ {2,}/g, ' ');
    return out;
  }

  if (mode === 'concise') {
    return out
      .replace(/\bin order to\b/gi, 'to')
      .replace(/\bdue to the fact that\b/gi, 'because')
      .replace(/\bat this point in time\b/gi, 'currently')
      .replace(/\bvery\s+/gi, '')
      .replace(/\breally\s+/gi, '')
      .replace(/ {2,}/g, ' ');
  }

  if (mode === 'formal') {
    return out
      .replace(/\bcan't\b/gi, 'cannot')
      .replace(/\bwon't\b/gi, 'will not')
      .replace(/\bdon't\b/gi, 'do not')
      .replace(/\bget\b/gi, 'obtain')
      .replace(/\bshow\b/gi, 'demonstrate')
      .replace(/\bbig\b/gi, 'significant');
  }

  // bullets
  const parts = out
    .split(/(?<=[.!?])\s+|\n+/)
    .map((s) => s.trim())
    .filter(Boolean);
  return parts.map((p) => `• ${p.replace(/^[•\-*]\s*/, '')}`).join('\n');
}

export function suggestExcelFormulasOffline(prompt: string, sheet: SheetData): { formula: string; explanation: string }[] {
  const q = prompt.toLowerCase();
  const headers: { col: number; letter: string; label: string }[] = [];
  for (let c = 0; c < Math.min(26, sheet.colCount); c++) {
    const val = sheet.cells[formatCellRef(0, c)]?.raw;
    if (val) headers.push({ col: c, letter: colIndexToLetter(c), label: val.toLowerCase() });
  }

  let lastRow = 2;
  for (const ref of Object.keys(sheet.cells)) {
    const m = /(\d+)$/.exec(ref);
    if (m) lastRow = Math.max(lastRow, parseInt(m[1], 10));
  }

  const matchedCol = headers.find((h) => q.includes(h.label)) || headers[1] || { letter: 'B', label: 'Column B' };
  const catCol = headers[0] || { letter: 'A', label: 'Column A' };
  const range = `${matchedCol.letter}2:${matchedCol.letter}${lastRow}`;

  const suggestions: { formula: string; explanation: string }[] = [];
  if (/sumif|where|condition|filter/.test(q)) {
    suggestions.push({
      formula: `=SUMIF(${catCol.letter}2:${catCol.letter}${lastRow}, "Criteria", ${range})`,
      explanation: `Conditional sum of ${matchedCol.label} matching ${catCol.label}.`,
    });
  }
  if (/sum|total|add/.test(q) || suggestions.length === 0) {
    suggestions.push({
      formula: `=SUM(${range})`,
      explanation: `Sums all numeric entries in ${matchedCol.label} (${range}).`,
    });
  }
  if (/avg|average|mean/.test(q) || suggestions.length < 2) {
    suggestions.push({
      formula: `=AVERAGE(${range})`,
      explanation: `Calculates the arithmetic mean of ${range}.`,
    });
  }
  if (/lookup|find|match/.test(q)) {
    suggestions.push({
      formula: `=XLOOKUP("Key", ${catCol.letter}2:${catCol.letter}${lastRow}, ${range}, "Not Found")`,
      explanation: `Looks up a key in ${catCol.label} and returns the corresponding value from ${matchedCol.label}.`,
    });
  }
  if (/max|min|high|low|top/.test(q)) {
    suggestions.push({
      formula: `=MAX(${range})`,
      explanation: `Finds the peak value in ${range}.`,
    });
  }
  return suggestions.slice(0, 4);
}

export function analyzeSheetDataOffline(sheets: SheetData[], activeSheetId: string): {
  summary: string;
  recommendedChart: { type: ChartType; title: string; dataRange: string } | null;
} {
  const sheet = sheets.find((s) => s.id === activeSheetId) || sheets[0];
  const evaluated = evaluateWorkbook(sheets);
  const vals = evaluated.values[sheet.id] || {};

  let lastRow = 0;
  let lastCol = 0;
  const colStats: { col: number; header: string; nums: number[] }[] = [];

  for (let c = 0; c < Math.min(12, sheet.colCount); c++) {
    const header = String(vals[formatCellRef(0, c)] ?? sheet.cells[formatCellRef(0, c)]?.raw ?? `Col ${colIndexToLetter(c)}`);
    const nums: number[] = [];
    for (let r = 1; r < Math.min(100, sheet.rowCount); r++) {
      const v = vals[formatCellRef(r, c)];
      if (v !== null && v !== undefined && v !== '') {
        lastRow = Math.max(lastRow, r);
        lastCol = Math.max(lastCol, c);
        if (typeof v === 'number') nums.push(v);
      }
    }
    if (nums.length > 0) colStats.push({ col: c, header, nums });
  }

  if (colStats.length === 0) {
    return {
      summary: 'No numeric series detected yet. Add numeric columns beneath header rows to generate statistical insights and chart recommendations.',
      recommendedChart: null,
    };
  }

  const lines = colStats.map((cs) => {
    const total = cs.nums.reduce((a, b) => a + b, 0);
    const mean = total / cs.nums.length;
    const min = Math.min(...cs.nums);
    const max = Math.max(...cs.nums);
    return `${cs.header}: sum ${total.toLocaleString()}, avg ${mean.toFixed(1)}, range ${min.toLocaleString()}–${max.toLocaleString()}`;
  });

  const recType: ChartType = colStats.length >= 2 ? 'column' : lastRow > 6 ? 'line' : 'pie';
  return {
    summary: `Analyzed ${lastRow} data rows across ${colStats.length} numeric series. ${lines.join(' | ')}`,
    recommendedChart: {
      type: recType,
      title: `${sheet.name} — Automated Summary`,
      dataRange: `A1:${colIndexToLetter(Math.max(1, lastCol))}${Math.max(2, lastRow + 1)}`,
    },
  };
}

export function generatePresentationOutlineOffline(topic: string, slideCount = 5): SlideData[] {
  const cleanTopic = topic.trim() || 'Strategic Initiative';
  const templates = [
    { title: cleanTopic, body: 'Executive Overview & Strategic Objectives', layout: 'title' as const, bg: '#0f172a', fg: '#f8fafc' },
    { title: 'Current Landscape & Drivers', body: '• Operational baseline and key constraints\n• Market demand and performance benchmarks\n• Priority opportunities for the next quarter', layout: 'title-content' as const, bg: '#ffffff', fg: '#0f172a' },
    { title: 'Proposed Architecture', body: '• Modular execution milestones\n• Resource allocation and ownership\n• Quality assurance and risk mitigation', layout: 'title-content' as const, bg: '#ffffff', fg: '#0f172a' },
    { title: 'Projected Impact & Metrics', body: '• Quantified efficiency gains\n• Cost variance and ROI horizon\n• Operational readiness checklist', layout: 'title-content' as const, bg: '#ffffff', fg: '#0f172a' },
    { title: 'Next Steps & Timeline', body: '• Immediate 30-day deliverables\n• Stakeholder review cadence\n• Final sign-off and rollout plan', layout: 'title-content' as const, bg: '#ffffff', fg: '#0f172a' },
  ];

  return templates.slice(0, slideCount).map((tpl, idx) => ({
    id: `ai-slide-${Date.now()}-${idx}`,
    layout: tpl.layout,
    background: tpl.bg,
    transition: 'fade',
    transitionDurationMs: 400,
    notes: `Speaker talking points for ${tpl.title}`,
    elements: [
      {
        id: `ai-el-t-${idx}`,
        type: 'text',
        x: 64,
        y: idx === 0 ? 170 : 48,
        width: 832,
        height: 76,
        zIndex: 1,
        text: tpl.title,
        fontSize: idx === 0 ? 42 : 30,
        fontWeight: 'bold',
        textColor: tpl.fg,
        textAlign: 'left',
      },
      {
        id: `ai-el-b-${idx}`,
        type: 'text',
        x: 64,
        y: idx === 0 ? 265 : 148,
        width: 832,
        height: 280,
        zIndex: 2,
        text: tpl.body,
        fontSize: idx === 0 ? 20 : 19,
        textColor: idx === 0 ? '#cbd5e1' : '#334155',
        textAlign: 'left',
      },
    ],
  }));
}

export function extractDocumentPlainText(doc: OfficeDocument): string {
  if (doc.wordData) {
    const div = document.createElement('div');
    div.innerHTML = doc.wordData.html;
    return `${doc.title} ${div.textContent || ''}`;
  }
  if (doc.excelData) {
    const parts: string[] = [doc.title];
    for (const s of doc.excelData.sheets) {
      parts.push(s.name);
      for (const c of Object.values(s.cells)) {
        if (c.raw) parts.push(c.raw);
      }
    }
    return parts.join(' ');
  }
  if (doc.pptData) {
    const parts: string[] = [doc.title];
    for (const sl of doc.pptData.slides) {
      parts.push(sl.notes);
      for (const el of sl.elements) if (el.text) parts.push(el.text);
    }
    return parts.join(' ');
  }
  if (doc.notesData) {
    return `${doc.title} ${doc.notesData.pages.map((p) => `${p.title} ${p.tags.join(' ')} ${p.bodyHtml}`).join(' ')}`;
  }
  return doc.title;
}

export function searchAndAnswerOffline(query: string, docs: OfficeDocument[]): {
  answer: string;
  matches: { docId: string; title: string; kind: string; snippet: string }[];
} {
  const terms = query
    .toLowerCase()
    .split(/\s+/)
    .filter((t) => t.length > 2);
  if (!terms.length) {
    return { answer: 'Enter a keyword or question to search across your local documents.', matches: [] };
  }

  const scored: { doc: OfficeDocument; score: number; snippet: string }[] = [];
  for (const d of docs) {
    if (d.deletedAt) continue;
    const text = extractDocumentPlainText(d).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
    const lower = text.toLowerCase();
    let score = 0;
    let firstPos = -1;
    for (const t of terms) {
      if (lower.includes(t)) {
        score += 2;
        if (firstPos === -1) firstPos = lower.indexOf(t);
      }
      if (d.title.toLowerCase().includes(t)) score += 3;
    }
    if (score > 0) {
      const start = Math.max(0, firstPos - 45);
      const snippet = text.slice(start, start + 160).trim();
      scored.push({ doc: d, score, snippet });
    }
  }

  scored.sort((a, b) => b.score - a.score);
  const top = scored.slice(0, 5);
  const answer = top.length
    ? `Found ${top.length} matching local ${top.length === 1 ? 'document' : 'documents'}. Top match "${top[0].doc.title}": ${top[0].snippet}`
    : 'No matching content found across your local documents.';

  return {
    answer,
    matches: top.map((m) => ({
      docId: m.doc.id,
      title: m.doc.title,
      kind: m.doc.kind,
      snippet: m.snippet,
    })),
  };
}
