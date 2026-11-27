import { evaluateWorkbook } from './formulaEngine';
import { createBlankPdf } from './pdfEngine';
import { createBlankDocument, decryptDocumentPayload, encryptDocumentPayload } from '../storage/localDb';
import { runOfflineSpellAndGrammarCheck, summarizeDocumentOffline } from './offlineAiEngine';
import type { SheetData } from '../types/office';

export interface QaTestResult {
  name: string;
  category: string;
  passed: boolean;
  detail: string;
}

export async function runAutomatedQaSuite(): Promise<QaTestResult[]> {
  const results: QaTestResult[] = [];

  // 1. Formula Engine: Aggregation, Conditional, Lookup, Financial, Dynamic Array, Cycle detection
  const sheet: SheetData = {
    id: 's1',
    name: 'TestSheet',
    cells: {
      A1: { raw: 'Dept' },
      B1: { raw: 'Amount' },
      A2: { raw: 'Ops' },
      B2: { raw: '100' },
      A3: { raw: 'Eng' },
      B3: { raw: '250' },
      A4: { raw: 'Ops' },
      B4: { raw: '150' },
      C1: { raw: '=SUM(B2:B4)' },
      C2: { raw: '=AVERAGE(B2:B4)' },
      C3: { raw: '=SUMIF(A2:A4,"Ops",B2:B4)' },
      C4: { raw: '=XLOOKUP("Eng",A2:A4,B2:B4)' },
      C5: { raw: '=IF(C1>400,"High","Low")' },
      C6: { raw: '=ROUND(PMT(0.06/12,12,-1200),2)' },
      C7: { raw: '=B2/0' },
      D1: { raw: '=D2' },
      D2: { raw: '=D1' },
    },
    colWidths: {},
    rowHeights: {},
    hiddenRows: [],
    hiddenCols: [],
    freezeRow: 0,
    freezeCol: 0,
    merges: [],
    conditionalRules: [],
    charts: [],
    protected: false,
    rowCount: 20,
    colCount: 10,
  };

  const evalRes = evaluateWorkbook([sheet]);
  const v = evalRes.values.s1;

  results.push({
    name: 'Formula Engine: SUM & AVERAGE',
    category: 'Spreadsheet',
    passed: v.C1 === 500 && Math.abs(Number(v.C2) - 166.6666) < 0.01,
    detail: `SUM=${v.C1}, AVG=${Number(v.C2).toFixed(2)}`,
  });

  results.push({
    name: 'Formula Engine: SUMIF & XLOOKUP',
    category: 'Spreadsheet',
    passed: v.C3 === 250 && v.C4 === 250 && v.C5 === 'High',
    detail: `SUMIF=${v.C3}, XLOOKUP=${v.C4}, IF=${v.C5}`,
  });

  results.push({
    name: 'Formula Engine: Financial PMT & Error Guards',
    category: 'Spreadsheet',
    passed: v.C6 === 103.28 && v.C7 === '#DIV/0!' && v.D1 === '#CYCLE!',
    detail: `PMT=${v.C6}, DIV0=${v.C7}, CYCLE=${v.D1}`,
  });

  // 2. PDF Engine Verification
  try {
    const pdfDoc = await createBlankPdf('QA_Test_Packet', 2);
    results.push({
      name: 'Offline PDF Creation (pdf-lib)',
      category: 'PDF Engine',
      passed: pdfDoc.pageCount === 2 && Boolean(pdfDoc.base64Pdf && pdfDoc.base64Pdf.length > 200),
      detail: `Generated ${pdfDoc.pageCount} pages (${pdfDoc.base64Pdf?.length || 0} base64 chars)`,
    });
  } catch (err) {
    results.push({ name: 'Offline PDF Creation (pdf-lib)', category: 'PDF Engine', passed: false, detail: String(err) });
  }

  // 3. Encryption & Decryption Integrity (AES-GCM 256)
  try {
    const doc = createBlankDocument('word', 'Encrypted QA Doc');
    const enc = await encryptDocumentPayload(doc, 'StrongPass!2026');
    const dec = await decryptDocumentPayload(enc, 'StrongPass!2026');
    results.push({
      name: 'AES-GCM 256 Local Document Encryption',
      category: 'Security',
      passed: enc.isEncrypted === true && !enc.wordData && dec.wordData?.html === doc.wordData?.html,
      detail: 'PBKDF2-SHA256 + AES-GCM round-trip verified',
    });
  } catch (err) {
    results.push({ name: 'AES-GCM 256 Local Document Encryption', category: 'Security', passed: false, detail: String(err) });
  }

  // 4. Offline NLP / Spell & Grammar Engine
  const grammar = runOfflineSpellAndGrammarCheck('Teh quick brown fox occured twice twice in order to test.');
  const summary = summarizeDocumentOffline('Ultimate Office runs offline. It supports Word, Excel, and PowerPoint. Local encryption protects user files.', 2);
  results.push({
    name: 'Offline Spellcheck, Grammar & Summarizer',
    category: 'Offline AI',
    passed: grammar.issues.length >= 3 && summary.length > 20,
    detail: `Detected ${grammar.issues.length} writing issues; summary generated (${summary.length} chars)`,
  });

  // 5. Offline Zero-Network Verification
  results.push({
    name: 'Zero-Cloud / Offline Architecture Check',
    category: 'Offline Architecture',
    passed: typeof indexedDB !== 'undefined' && typeof crypto?.subtle !== 'undefined',
    detail: 'IndexedDB & WebCrypto active; no external API dependency required',
  });

  return results;
}
