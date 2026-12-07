import React, { useState, useEffect, useRef, useMemo } from 'react';
import {
  X,
  Check,
  Wand2,
  Sparkles,
  CheckCircle2,
  Printer,
  ShieldCheck,
  Download,
  Info,
  ExternalLink,
  Zap,
  MessageSquarePlus,
  BookmarkMinus,
} from 'lucide-react';
import { QAIssue, ReportStats } from '../types';

interface WordTaskpaneSimulatorProps {
  isOpen: boolean;
  onClose: () => void;
  documentContent: string;
  filename: string;
  issues: QAIssue[];
  stats: ReportStats;
  onApplyFix: (issueId: string) => void;
  onApplyAllFixes: () => void;
  onIgnoreTerm?: (term: string) => void;
  onOpenAddinModal: () => void;
}

const CATEGORY_LABELS: Record<string, string> = {
  all: 'All',
  'data-continuity': 'Continuity',
  placeholder: 'Draft / TBD',
  uniformity: 'Uniformity',
  grammar: 'Grammar',
  typography: 'Typography',
  'ai-extended': 'Gemini AI',
};

function highlightMatchInText(text: string, needle?: string): React.ReactNode {
  if (!needle || !needle.trim()) return text;
  const idx = text.indexOf(needle);
  if (idx === -1) return text;
  return (
    <>
      {text.slice(0, idx)}
      <mark className="bg-yellow-300 text-slate-950 font-medium px-1 py-0.5 rounded-xs ring-2 ring-blue-500 shadow-xs">
        {needle}
      </mark>
      {text.slice(idx + needle.length)}
    </>
  );
}

export const WordTaskpaneSimulator: React.FC<WordTaskpaneSimulatorProps> = ({
  isOpen,
  onClose,
  documentContent,
  filename,
  issues,
  stats,
  onApplyFix,
  onApplyAllFixes,
  onIgnoreTerm,
  onOpenAddinModal,
}) => {
  const [selectedIssueId, setSelectedIssueId] = useState<string | null>(issues[0]?.id || null);
  const [activeCategory, setActiveCategory] = useState<string>('all');
  const [activeRibbonTab, setActiveRibbonTab] = useState<'home' | 'docuverify' | 'insert' | 'layout'>('docuverify');
  const [commentedIssueIds, setCommentedIssueIds] = useState<Set<string>>(new Set());
  const [toast, setToast] = useState<string | null>(null);
  const docViewRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (issues.length > 0 && (!selectedIssueId || !issues.some((i) => i.id === selectedIssueId))) {
      setSelectedIssueId(issues[0].id);
    }
  }, [issues, selectedIssueId]);

  const categoryCounts = useMemo(() => {
    const map: Record<string, number> = { all: issues.length };
    for (const iss of issues) {
      map[iss.category] = (map[iss.category] || 0) + 1;
    }
    return map;
  }, [issues]);

  const availableCategories = useMemo(() => {
    const ordered = ['all', 'data-continuity', 'placeholder', 'uniformity', 'grammar', 'typography', 'ai-extended'];
    return ordered.filter((cat) => cat === 'all' || (categoryCounts[cat] || 0) > 0);
  }, [categoryCounts]);

  if (!isOpen) return null;

  const showNotification = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast(null), 2500);
  };

  const filteredIssues =
    activeCategory === 'all' ? issues : issues.filter((i) => i.category === activeCategory);

  const selectedIssue = issues.find((i) => i.id === selectedIssueId);

  const handleFixAndNotify = (issueId: string) => {
    onApplyFix(issueId);
    showNotification('Replaced text in Word document via Word.run()');
  };

  const handleFixAllAndNotify = () => {
    onApplyAllFixes();
    showNotification('Auto-corrected verified issues in Word document!');
  };

  const handleAddSimulatedComment = (issue: QAIssue) => {
    setCommentedIssueIds((prev) => new Set([...prev, issue.id]));
    setSelectedIssueId(issue.id);
    showNotification('Inserted [DocuVerify QA] review comment in Word margin');
  };

  const handleSimulateNativePrint = () => {
    window.print();
  };

  // Parse content blocks into paragraphs or Markdown tables for authentic Word page preview
  const blocks = documentContent.split(/\n{2,}/);

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/75 backdrop-blur-xs p-2 sm:p-4 overflow-hidden animate-in fade-in duration-200">
      <div
        className="bg-slate-100 rounded-2xl shadow-2xl border border-slate-300 w-full max-w-7xl h-[95vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Top OS Window Bar (Microsoft Word Native Title Bar) */}
        <div className="bg-[#2B579A] text-white px-4 py-2 flex items-center justify-between select-none">
          <div className="flex items-center gap-2 min-w-0">
            <div className="w-5 h-5 rounded bg-white text-[#2B579A] font-bold text-xs flex items-center justify-center shadow-xs shrink-0">
              W
            </div>
            <span className="text-xs font-semibold tracking-wide truncate">
              {filename} - Microsoft Word (Taskpane Bridge)
            </span>
            <span className="hidden sm:inline-block ml-2 px-2 py-0.5 rounded bg-blue-500/30 text-blue-100 text-[10px] font-mono border border-blue-400/30 shrink-0">
              Office.js WordApi
            </span>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              onClick={onOpenAddinModal}
              className="flex items-center gap-1.5 px-2.5 py-1 rounded bg-blue-700 hover:bg-blue-600 text-white text-xs font-medium transition cursor-pointer"
              title="Download manifest to install in Microsoft Word"
            >
              <Download className="w-3 h-3" />
              <span>Get Word manifest.xml</span>
            </button>
            <button
              onClick={onClose}
              className="p-1 rounded hover:bg-rose-600 text-white/80 hover:text-white transition cursor-pointer"
              title="Exit simulator"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Word Ribbon */}
        <div className="bg-white border-b border-slate-200 select-none">
          <div className="flex items-center px-4 pt-1 gap-1 text-xs border-b border-slate-200">
            {(['home', 'insert', 'layout'] as const).map((tab) => (
              <button
                key={tab}
                onClick={() => setActiveRibbonTab(tab)}
                className={`px-3 py-1 font-medium capitalize transition rounded-t ${
                  activeRibbonTab === tab
                    ? 'bg-slate-100 text-[#2B579A] font-bold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {tab}
              </button>
            ))}
            <button
              onClick={() => setActiveRibbonTab('docuverify')}
              className={`px-3 py-1.5 font-bold transition rounded-t flex items-center gap-1.5 tabular-nums ${
                activeRibbonTab === 'docuverify'
                  ? 'bg-blue-50 text-[#2B579A] border-t-2 border-t-[#2B579A] border-x border-slate-200'
                  : 'text-blue-700 hover:bg-blue-50/50'
              }`}
            >
              <Sparkles className="w-3.5 h-3.5 text-blue-600" />
              <span>DocuVerify QA</span>
              <span className="px-1.5 py-0.2 rounded-full bg-rose-500 text-white text-[10px] font-bold">
                {issues.length}
              </span>
            </button>
          </div>

          <div className="px-4 py-2 bg-slate-50 flex items-center justify-between text-xs min-h-[52px]">
            {activeRibbonTab === 'docuverify' ? (
              <div className="flex items-center gap-4">
                <div className="flex items-center gap-2 border-r border-slate-200 pr-4">
                  <button
                    onClick={handleFixAllAndNotify}
                    disabled={issues.filter((i) => i.autoApplicable).length === 0}
                    className="flex flex-col items-center gap-0.5 px-3 py-1 bg-white hover:bg-emerald-50 border border-slate-200 hover:border-emerald-300 rounded text-slate-700 hover:text-emerald-700 transition disabled:opacity-50"
                  >
                    <Wand2 className="w-4 h-4 text-emerald-600" />
                    <span className="text-[10px] font-bold tabular-nums">
                      Auto-Fix All ({issues.filter((i) => i.autoApplicable).length})
                    </span>
                  </button>
                  <button
                    onClick={() => {
                      if (selectedIssue && selectedIssue.suggestedText) handleFixAndNotify(selectedIssue.id);
                    }}
                    disabled={!selectedIssue?.suggestedText}
                    className="flex flex-col items-center gap-0.5 px-3 py-1 bg-white hover:bg-blue-50 border border-slate-200 hover:border-blue-300 rounded text-slate-700 hover:text-blue-700 transition disabled:opacity-50"
                  >
                    <Check className="w-4 h-4 text-blue-600" />
                    <span className="text-[10px] font-bold">Fix Selected</span>
                  </button>
                  <button
                    onClick={() => {
                      if (selectedIssue) handleAddSimulatedComment(selectedIssue);
                    }}
                    disabled={!selectedIssue}
                    className="flex flex-col items-center gap-0.5 px-3 py-1 bg-white hover:bg-amber-50 border border-slate-200 hover:border-amber-300 rounded text-slate-700 hover:text-amber-800 transition disabled:opacity-50"
                  >
                    <MessageSquarePlus className="w-4 h-4 text-amber-600" />
                    <span className="text-[10px] font-bold">Add Comment</span>
                  </button>
                </div>

                <div className="flex items-center gap-3 text-xs text-slate-600">
                  <span className="font-semibold text-emerald-700 flex items-center gap-1">
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    Word.run Connected
                  </span>
                  <span className="text-slate-300">|</span>
                  <div className="flex items-center gap-1.5">
                    <span className="text-slate-400">Score:</span>
                    <span className="font-bold text-slate-900 bg-white px-2 py-0.5 rounded border border-slate-200 tabular-nums">
                      {stats.qualityScore}/100
                    </span>
                  </div>
                </div>
              </div>
            ) : (
              <div className="flex items-center gap-3 text-xs text-slate-500 italic">
                Standard Microsoft Word ribbon commands active. Select the &quot;DocuVerify QA&quot; tab to inspect issues.
              </div>
            )}

            <div className="flex items-center gap-2">
              <button
                onClick={handleSimulateNativePrint}
                className="flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-slate-100 border border-slate-200 text-slate-700 rounded text-xs font-semibold transition"
              >
                <Printer className="w-3.5 h-3.5 text-rose-600" />
                <span>Word Export PDF</span>
              </button>
            </div>
          </div>
        </div>

        {/* Toast Alert */}
        {toast && (
          <div className="bg-emerald-600 text-white px-4 py-1.5 text-xs font-semibold flex items-center justify-center gap-2">
            <Check className="w-4 h-4" />
            <span>{toast}</span>
          </div>
        )}

        {/* Main Body: Word Canvas (Left) + Word Taskpane (Right) */}
        <div className="flex-1 flex overflow-hidden">
          <div
            ref={docViewRef}
            className="flex-1 bg-slate-200/80 p-4 sm:p-8 overflow-y-auto flex flex-col items-center"
          >
            <div className="w-full max-w-[820px] min-h-[1050px] bg-white shadow-xl border border-slate-300 rounded-sm p-10 sm:p-14 text-slate-800 text-sm leading-relaxed relative">
              <div className="border-b border-slate-200 pb-3 mb-6 flex items-center justify-between text-xs text-slate-400">
                <span className="font-semibold text-slate-600">MICROSOFT WORD DOCUMENT VIEW</span>
                <span>{filename}</span>
              </div>

              <div className="space-y-4 text-sm text-slate-800">
                {blocks.map((block, bIdx) => {
                  const trimmed = block.trim();
                  const lines = trimmed.split('\n');
                  const isMarkdownTable =
                    lines.length >= 2 && lines[0].trim().startsWith('|') && lines[1].includes('---');

                  if (isMarkdownTable) {
                    const parseRow = (line: string) =>
                      line
                        .trim()
                        .replace(/^\|/, '')
                        .replace(/\|$/, '')
                        .split('|')
                        .map((c) => c.trim());

                    const headers = parseRow(lines[0]);
                    const bodyRows = lines.slice(2).filter((l) => l.trim().startsWith('|')).map(parseRow);
                    const needle = selectedIssue?.originalText;

                    return (
                      <div key={bIdx} className="overflow-x-auto my-3">
                        <table className="w-full border-collapse border border-slate-300 text-xs">
                          <thead>
                            <tr className="bg-slate-100">
                              {headers.map((h, hIdx) => (
                                <th
                                  key={hIdx}
                                  className="border border-slate-300 px-3 py-2 text-left font-bold text-slate-800"
                                >
                                  {highlightMatchInText(h, needle)}
                                </th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {bodyRows.map((row, rIdx) => {
                              const rowRaw = lines[rIdx + 2] || '';
                              const rowMatches = Boolean(needle && (rowRaw.includes(needle) || needle.includes(rowRaw.trim())));
                              return (
                                <tr key={rIdx} className={rowMatches ? 'bg-yellow-50' : 'bg-white'}>
                                  {row.map((cell, cIdx) => (
                                    <td
                                      key={cIdx}
                                      className="border border-slate-300 px-3 py-1.5 text-slate-700 tabular-nums"
                                    >
                                      {highlightMatchInText(cell, needle)}
                                    </td>
                                  ))}
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    );
                  }

                  const hasSelectedIssue = selectedIssue && block.includes(selectedIssue.originalText);
                  if (hasSelectedIssue && selectedIssue) {
                    const isCommented = commentedIssueIds.has(selectedIssue.id);
                    return (
                      <div key={bIdx} className="relative bg-yellow-50/50 p-1.5 -mx-1.5 rounded">
                        <p className="whitespace-pre-wrap">
                          {highlightMatchInText(block, selectedIssue.originalText)}
                        </p>
                        <span
                          className={`hidden xl:flex absolute -right-32 top-0 w-28 p-1.5 border text-[10px] rounded shadow-xs flex-col gap-0.5 ${
                            isCommented
                              ? 'bg-amber-100 border-amber-400 text-amber-950'
                              : 'bg-yellow-100 border-yellow-300 text-yellow-900'
                          }`}
                        >
                          <strong className="font-bold flex items-center gap-1">
                            <Info className="w-2.5 h-2.5 shrink-0" />
                            {isCommented ? 'Word Comment' : 'DocuVerify'}
                          </strong>
                          <span className="line-clamp-2">{selectedIssue.title}</span>
                        </span>
                      </div>
                    );
                  }

                  if (trimmed.startsWith('# ')) {
                    return (
                      <h1 key={bIdx} className="text-xl font-bold text-slate-900 border-b pb-2 pt-2">
                        {trimmed.replace(/^# /, '')}
                      </h1>
                    );
                  }
                  if (trimmed.startsWith('## ')) {
                    return (
                      <h2 key={bIdx} className="text-base font-bold text-slate-800 pt-2">
                        {trimmed.replace(/^## /, '')}
                      </h2>
                    );
                  }
                  if (trimmed.startsWith('### ')) {
                    return (
                      <h3 key={bIdx} className="text-sm font-bold text-slate-700">
                        {trimmed.replace(/^### /, '')}
                      </h3>
                    );
                  }

                  return (
                    <p key={bIdx} className="whitespace-pre-wrap">
                      {block}
                    </p>
                  );
                })}
              </div>

              <div className="border-t border-slate-200 pt-3 mt-12 flex items-center justify-between text-xs text-slate-400">
                <span>Verified by DocuVerify QA Engine</span>
                <span>Word Taskpane Bridge</span>
              </div>
            </div>
          </div>

          {/* RIGHT: Docked Microsoft Word Taskpane */}
          <div className="w-[360px] sm:w-[400px] bg-white border-l border-slate-300 flex flex-col shadow-lg z-10 shrink-0">
            <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <div className="w-7 h-7 rounded-lg bg-blue-600 text-white flex items-center justify-center font-bold text-xs shadow-xs">
                  <ShieldCheck className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="text-xs font-bold text-slate-800">DocuVerify QA Assistant</h3>
                  <p className="text-[10px] text-emerald-700 font-medium flex items-center gap-1">
                    <span className="w-1.5 h-1.5 rounded-full bg-emerald-500 animate-pulse" />
                    Docked in Word Taskpane
                  </p>
                </div>
              </div>

              <button
                onClick={onOpenAddinModal}
                className="text-[11px] text-blue-600 hover:underline font-semibold flex items-center gap-1"
                title="Install in Microsoft Word"
              >
                <span>Install</span>
                <ExternalLink className="w-3 h-3" />
              </button>
            </div>

            {/* Quality Summary & Filter Chips */}
            <div className="p-3 border-b border-slate-100 bg-white space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-slate-700">Document Health</span>
                <span className="px-2 py-0.5 rounded text-xs font-bold bg-blue-50 text-blue-800 border border-blue-200 tabular-nums">
                  {stats.qualityScore}/100 Score
                </span>
              </div>

              <div className="flex items-center gap-1 overflow-x-auto py-1">
                {availableCategories.map((cat) => (
                  <button
                    key={cat}
                    onClick={() => setActiveCategory(cat)}
                    className={`px-2 py-0.5 rounded text-[11px] font-semibold whitespace-nowrap transition tabular-nums ${
                      activeCategory === cat
                        ? 'bg-blue-600 text-white'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    {CATEGORY_LABELS[cat] || cat} ({categoryCounts[cat] || 0})
                  </button>
                ))}
              </div>
            </div>

            {/* Issue Cards List */}
            <div className="flex-1 p-3 overflow-y-auto space-y-2.5 bg-slate-50/50">
              {filteredIssues.length === 0 ? (
                <div className="p-8 text-center text-slate-400 space-y-2">
                  <CheckCircle2 className="w-8 h-8 text-emerald-500 mx-auto" />
                  <p className="text-xs font-bold text-slate-700">All Issues Resolved!</p>
                  <p className="text-[11px]">The document meets all Word QA and continuity rules.</p>
                </div>
              ) : (
                filteredIssues.map((issue) => {
                  const isSelected = issue.id === selectedIssueId;
                  return (
                    <div
                      key={issue.id}
                      onClick={() => setSelectedIssueId(issue.id)}
                      className={`p-3 rounded-xl border transition cursor-pointer text-xs space-y-2 ${
                        isSelected
                          ? 'bg-white border-blue-500 shadow-md ring-1 ring-blue-500'
                          : 'bg-white border-slate-200 hover:border-slate-300'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-1.5">
                        <span className="font-bold text-slate-900 leading-snug">{issue.title}</span>
                        <span
                          className={`text-[10px] font-bold px-1.5 py-0.5 rounded capitalize shrink-0 ${
                            issue.severity === 'critical'
                              ? 'bg-rose-100 text-rose-800'
                              : issue.severity === 'warning'
                              ? 'bg-amber-100 text-amber-800'
                              : 'bg-blue-100 text-blue-800'
                          }`}
                        >
                          {issue.severity}
                        </span>
                      </div>

                      <p className="text-[11px] text-slate-600 leading-relaxed">{issue.description}</p>

                      <div className="space-y-1 pt-1 text-[11px] font-mono">
                        <div className="bg-rose-50 text-rose-800 p-1.5 rounded border border-rose-100 break-words">
                          {issue.originalText}
                        </div>
                        {issue.suggestedText && (
                          <div className="bg-emerald-50 text-emerald-800 p-1.5 rounded border border-emerald-100 font-semibold flex items-center justify-between gap-1">
                            <span className="break-words">{issue.suggestedText}</span>
                            <Check className="w-3 h-3 text-emerald-600 shrink-0" />
                          </div>
                        )}
                      </div>

                      <div className="pt-1 flex items-center gap-1.5 flex-wrap">
                        {issue.suggestedText && (
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              handleFixAndNotify(issue.id);
                            }}
                            className="flex-1 py-1.5 px-3 bg-blue-600 hover:bg-blue-700 text-white font-bold rounded-lg transition flex items-center justify-center gap-1.5 shadow-2xs"
                          >
                            <Zap className="w-3 h-3" />
                            <span>Fix in Word</span>
                          </button>
                        )}
                        <button
                          onClick={(e) => {
                            e.stopPropagation();
                            handleAddSimulatedComment(issue);
                          }}
                          className="py-1.5 px-2.5 bg-amber-50 hover:bg-amber-100 border border-amber-200 text-amber-800 font-semibold rounded-lg transition flex items-center gap-1"
                          title="Insert Word review comment"
                        >
                          <MessageSquarePlus className="w-3 h-3" />
                          <span>Comment</span>
                        </button>
                        {onIgnoreTerm && (
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              onIgnoreTerm(issue.originalText);
                            }}
                            className="py-1.5 px-2 bg-slate-100 hover:bg-slate-200 text-slate-500 rounded-lg transition"
                            title="Always ignore term"
                          >
                            <BookmarkMinus className="w-3 h-3" />
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })
              )}
            </div>

            <div className="p-3 bg-slate-50 border-t border-slate-200 space-y-2">
              <button
                onClick={handleFixAllAndNotify}
                disabled={issues.filter((i) => i.autoApplicable).length === 0}
                className="w-full py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-xl shadow-xs transition flex items-center justify-center gap-1.5 disabled:opacity-50 tabular-nums"
              >
                <Wand2 className="w-3.5 h-3.5" />
                <span>Auto-Fix All Verified ({issues.filter((i) => i.autoApplicable).length})</span>
              </button>

              <div className="flex items-center justify-between text-[11px] text-slate-500 pt-1">
                <span>Runs natively inside Word via Office.js</span>
                <button onClick={onOpenAddinModal} className="text-blue-600 hover:underline font-semibold">
                  Install Add-in
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
