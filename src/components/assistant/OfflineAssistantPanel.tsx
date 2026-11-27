import React, { useState } from 'react';
import { Bot, Search, Sparkles, X } from 'lucide-react';
import type { OfficeDocument } from '../../types/office';
import {
  analyzeSheetDataOffline,
  extractDocumentPlainText,
  generatePresentationOutlineOffline,
  rewriteTextOffline,
  searchAndAnswerOffline,
  suggestExcelFormulasOffline,
  summarizeDocumentOffline,
} from '../../engines/offlineAiEngine';

interface OfflineAssistantPanelProps {
  activeDoc: OfficeDocument | null;
  allDocs: OfficeDocument[];
  onUpdateDoc: (doc: OfficeDocument) => void;
  onOpenDoc: (id: string) => void;
  onClose: () => void;
}

export const OfflineAssistantPanel: React.FC<OfflineAssistantPanelProps> = ({
  activeDoc,
  allDocs,
  onUpdateDoc,
  onOpenDoc,
  onClose,
}) => {
  const [prompt, setPrompt] = useState('');
  const [output, setOutput] = useState<string>('Local offline assistant ready. Analyze the active document, generate slide outlines, suggest spreadsheet formulas, or search all local files.');
  const [formulaPrompt, setFormulaPrompt] = useState('sum revenue');
  const [slideTopic, setSlideTopic] = useState('Quarterly Operational Review');
  const [matches, setMatches] = useState<{ docId: string; title: string; kind: string; snippet: string }[]>([]);

  const handleSearch = () => {
    const res = searchAndAnswerOffline(prompt, allDocs);
    setOutput(res.answer);
    setMatches(res.matches);
  };

  return (
    <aside className="w-84 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col h-full shrink-0 text-slate-900 dark:text-slate-100">
      <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200 dark:border-slate-800">
        <div className="flex items-center gap-2 text-xs font-semibold">
          <Bot className="w-4 h-4 text-[var(--office-accent)]" />
          <span>Local Offline Assistant</span>
        </div>
        <button onClick={onClose} className="text-slate-400 hover:text-slate-700 dark:hover:text-slate-200">
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="p-3 space-y-4 overflow-y-auto flex-1 text-xs">
        {/* Local Document Search & Q&A */}
        <div className="space-y-2">
          <div className="font-semibold text-slate-500">Search &amp; Ask Across Local Files</div>
          <div className="flex gap-1.5">
            <input
              value={prompt}
              onChange={(e) => setPrompt(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && handleSearch()}
              placeholder="Ask or search local docs..."
              className="flex-1 px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 outline-none"
            />
            <button onClick={handleSearch} className="px-2.5 py-1.5 rounded bg-[var(--office-accent)] text-white">
              <Search className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        {/* Context Actions for Word */}
        {activeDoc?.kind === 'word' && activeDoc.wordData && (
          <div className="space-y-2 pt-2 border-t border-slate-100 dark:border-slate-800">
            <div className="font-semibold text-slate-500">Word Writing Tools</div>
            <div className="grid grid-cols-2 gap-1.5">
              <button
                onClick={() => {
                  const text = extractDocumentPlainText(activeDoc);
                  setOutput(summarizeDocumentOffline(text, 3));
                  setMatches([]);
                }}
                className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-left font-medium"
              >
                Summarize Doc
              </button>
              <button
                onClick={() => {
                  const text = extractDocumentPlainText(activeDoc);
                  setOutput(rewriteTextOffline(text, 'concise'));
                  setMatches([]);
                }}
                className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-left font-medium"
              >
                Make Concise
              </button>
              <button
                onClick={() => {
                  const text = extractDocumentPlainText(activeDoc);
                  setOutput(rewriteTextOffline(text, 'formal'));
                  setMatches([]);
                }}
                className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-left font-medium"
              >
                Formal Tone
              </button>
              <button
                onClick={() => {
                  const text = extractDocumentPlainText(activeDoc);
                  setOutput(rewriteTextOffline(text, 'bullets'));
                  setMatches([]);
                }}
                className="px-2.5 py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-left font-medium"
              >
                Convert to Bullets
              </button>
            </div>
          </div>
        )}

        {/* Context Actions for Excel */}
        {activeDoc?.kind === 'excel' && activeDoc.excelData && (
          <div className="space-y-2 pt-2 border-t border-slate-100 dark:border-slate-800">
            <div className="font-semibold text-slate-500">Spreadsheet Insights &amp; Formulas</div>
            <div className="flex gap-1.5">
              <input
                value={formulaPrompt}
                onChange={(e) => setFormulaPrompt(e.target.value)}
                placeholder="Describe formula..."
                className="flex-1 px-2 py-1 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
              />
              <button
                onClick={() => {
                  const sheet = activeDoc.excelData!.sheets.find((s) => s.id === activeDoc.excelData!.activeSheetId) || activeDoc.excelData!.sheets[0];
                  const suggs = suggestExcelFormulasOffline(formulaPrompt, sheet);
                  setOutput(suggs.map((s) => `${s.formula}\n  → ${s.explanation}`).join('\n\n'));
                  setMatches([]);
                }}
                className="px-2.5 py-1 rounded bg-[var(--office-accent)] text-white"
              >
                Suggest
              </button>
            </div>
            <button
              onClick={() => {
                const res = analyzeSheetDataOffline(activeDoc.excelData!.sheets, activeDoc.excelData!.activeSheetId);
                setOutput(res.summary);
                setMatches([]);
                if (res.recommendedChart) {
                  const rec = res.recommendedChart;
                  const nextSheets = activeDoc.excelData!.sheets.map((s) =>
                    s.id === activeDoc.excelData!.activeSheetId
                      ? { ...s, charts: [...s.charts, { id: `ai-ch-${Date.now()}`, title: rec.title, type: rec.type, dataRange: rec.dataRange, showLegend: true, showGrid: true }] }
                      : s
                  );
                  onUpdateDoc({ ...activeDoc, excelData: { ...activeDoc.excelData!, sheets: nextSheets } });
                }
              }}
              className="w-full py-1.5 rounded bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 font-medium flex items-center justify-center gap-1.5"
            >
              <Sparkles className="w-3.5 h-3.5" /> Analyze Data &amp; Insert Chart
            </button>
          </div>
        )}

        {/* Context Actions for PowerPoint */}
        {activeDoc?.kind === 'powerpoint' && activeDoc.pptData && (
          <div className="space-y-2 pt-2 border-t border-slate-100 dark:border-slate-800">
            <div className="font-semibold text-slate-500">Slide Deck Outline Generator</div>
            <input
              value={slideTopic}
              onChange={(e) => setSlideTopic(e.target.value)}
              placeholder="Presentation topic..."
              className="w-full px-2.5 py-1.5 rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
            />
            <button
              onClick={() => {
                const generated = generatePresentationOutlineOffline(slideTopic, 5);
                onUpdateDoc({
                  ...activeDoc,
                  updatedAt: Date.now(),
                  pptData: { ...activeDoc.pptData!, slides: [...activeDoc.pptData!.slides, ...generated] },
                });
                setOutput(`Added ${generated.length} structured slides for "${slideTopic}".`);
                setMatches([]);
              }}
              className="w-full py-1.5 rounded bg-[var(--office-accent)] text-white font-medium"
            >
              Append 5 Slides to Deck
            </button>
          </div>
        )}

        {/* Output Card */}
        <div className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 whitespace-pre-wrap leading-relaxed text-slate-700 dark:text-slate-200">
          {output}
        </div>

        {matches.length > 0 && (
          <div className="space-y-1.5">
            <div className="font-semibold text-slate-500">Matching Documents</div>
            {matches.map((m) => (
              <button
                key={m.docId}
                onClick={() => onOpenDoc(m.docId)}
                className="w-full text-left p-2 rounded border border-slate-200 dark:border-slate-800 hover:border-[var(--office-accent)]"
              >
                <div className="font-semibold">{m.title}</div>
                <div className="text-[11px] text-slate-400 truncate">{m.snippet}</div>
              </button>
            ))}
          </div>
        )}
      </div>
    </aside>
  );
};
