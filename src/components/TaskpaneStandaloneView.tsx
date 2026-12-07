import React, { useState, useEffect, useMemo } from 'react';
import {
  ShieldCheck,
  RefreshCw,
  CheckCircle2,
  Wand2,
  Check,
  Zap,
  ArrowLeft,
  SlidersHorizontal,
  MessageSquarePlus,
  Sparkles,
  BookmarkMinus,
  Loader2,
  Search,
  Table2,
} from 'lucide-react';
import { QAIssue, RuleConfig } from '../types';
import {
  runFullDocumentQA,
  applySingleFix,
  applyAllVerifiedFixes,
  DEFAULT_RULE_CONFIG,
} from '../services/qaEngine';
import {
  detectOfficeHost,
  readWordDocument,
  highlightInNativeWord,
  fixInNativeWord,
  fixBatchInNativeWord,
  addCommentInNativeWord,
  OfficeHostInfo,
} from '../services/officeAddinService';
import { runAIExtendedAudit } from '../services/aiAuditService';

interface TaskpaneStandaloneViewProps {
  onExitTaskpaneMode: () => void;
  initialContent?: string;
  initialFilename?: string;
  initialRuleConfig?: RuleConfig;
  onUpdateRuleConfig?: (config: RuleConfig) => void;
  onAddCustomIgnoredTerm?: (term: string) => void;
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

export const TaskpaneStandaloneView: React.FC<TaskpaneStandaloneViewProps> = ({
  onExitTaskpaneMode,
  initialContent = '',
  initialFilename = 'Active Document.docx',
  initialRuleConfig,
  onUpdateRuleConfig,
  onAddCustomIgnoredTerm,
}) => {
  const [content, setContent] = useState<string>(initialContent);
  const [filename, setFilename] = useState<string>(initialFilename);
  const [tableCount, setTableCount] = useState<number>(0);
  const [hostInfo, setHostInfo] = useState<OfficeHostInfo | null>(null);
  const [isReadingHost, setIsReadingHost] = useState(false);
  const [isAiScanning, setIsAiScanning] = useState(false);
  const [aiIssues, setAiIssues] = useState<QAIssue[]>([]);
  const [selectedIssueId, setSelectedIssueId] = useState<string | null>(null);
  const [activeCategory, setActiveCategory] = useState<string>('all');
  const [showSettingsPanel, setShowSettingsPanel] = useState(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  const [localRuleConfig, setLocalRuleConfig] = useState<RuleConfig>(() => {
    if (initialRuleConfig) return initialRuleConfig;
    try {
      const saved = typeof window !== 'undefined' ? window.localStorage.getItem('docuverify_rule_config') : null;
      if (saved) return { ...DEFAULT_RULE_CONFIG, ...JSON.parse(saved) };
    } catch {
      // ignore storage errors
    }
    return DEFAULT_RULE_CONFIG;
  });

  const activeConfig = initialRuleConfig || localRuleConfig;

  const updateConfig = (next: RuleConfig) => {
    setLocalRuleConfig(next);
    try {
      if (typeof window !== 'undefined') {
        window.localStorage.setItem('docuverify_rule_config', JSON.stringify(next));
      }
    } catch {
      // ignore storage errors
    }
    if (onUpdateRuleConfig) {
      onUpdateRuleConfig(next);
    }
  };

  const addIgnoredTerm = (term: string) => {
    const cleaned = term.trim();
    if (cleaned.length < 2) return;
    if (onAddCustomIgnoredTerm) {
      onAddCustomIgnoredTerm(cleaned);
    } else {
      const existing = activeConfig.customIgnoredTerms || [];
      if (!existing.some((t) => t.toLowerCase() === cleaned.toLowerCase())) {
        updateConfig({ ...activeConfig, customIgnoredTerms: [...existing, cleaned] });
      }
    }
    showToast(`Ignored "${cleaned}" across audits`);
  };

  useEffect(() => {
    async function init() {
      const info = await detectOfficeHost();
      setHostInfo(info);

      if (info.isOfficeHost && info.hostType === 'Word') {
        setIsReadingHost(true);
        const doc = await readWordDocument();
        setIsReadingHost(false);
        if (doc && doc.text) {
          setContent(doc.text);
          setFilename(doc.title);
          setTableCount(doc.tableCount);
        }
      }
    }
    init();
  }, []);

  const showToast = (msg: string) => {
    setToastMessage(msg);
    setTimeout(() => setToastMessage(null), 2600);
  };

  const { issues: deterministicIssues, stats } = useMemo(
    () => runFullDocumentQA(content, activeConfig),
    [content, activeConfig]
  );

  const issues = useMemo(() => {
    if (aiIssues.length === 0) return deterministicIssues;
    const existingKeys = new Set(deterministicIssues.map((i) => i.originalText.trim().toLowerCase()));
    const mergedAi = aiIssues.filter(
      (ai) => ai.originalText && !existingKeys.has(ai.originalText.trim().toLowerCase()) && content.includes(ai.originalText)
    );
    return [...deterministicIssues, ...mergedAi];
  }, [deterministicIssues, aiIssues, content]);

  useEffect(() => {
    if (issues.length > 0 && (!selectedIssueId || !issues.some((i) => i.id === selectedIssueId))) {
      setSelectedIssueId(issues[0].id);
    }
  }, [issues, selectedIssueId]);

  const handleSyncFromWord = async () => {
    setIsReadingHost(true);
    const doc = await readWordDocument();
    setIsReadingHost(false);
    if (doc && doc.text) {
      setContent(doc.text);
      setFilename(doc.title);
      setTableCount(doc.tableCount);
      showToast(
        doc.tableCount > 0
          ? `Synced Word document & ${doc.tableCount} table${doc.tableCount > 1 ? 's' : ''}`
          : 'Synced live text from Microsoft Word'
      );
    } else {
      showToast('Re-scanned active document text');
    }
  };

  const handleRunAiAudit = async () => {
    if (isAiScanning || !content.trim()) return;
    setIsAiScanning(true);
    showToast('Running Gemini 4 Flash deep audit...');
    try {
      const res = await runAIExtendedAudit(content, filename);
      if (res.success && res.issues) {
        setAiIssues(res.issues);
        showToast(`Gemini audit complete: ${res.issues.length} findings`);
      } else {
        showToast(res.error || 'Gemini audit found no additional issues');
      }
    } catch (err: any) {
      showToast(`AI audit error: ${err?.message || 'Unavailable'}`);
    } finally {
      setIsAiScanning(false);
    }
  };

  const handleSelectIssue = async (issue: QAIssue) => {
    setSelectedIssueId(issue.id);
    if (hostInfo?.isOfficeHost && hostInfo.hostType === 'Word') {
      const highlighted = await highlightInNativeWord(issue.originalText);
      if (highlighted) {
        showToast('Located & highlighted in Word');
      } else {
        showToast('Could not locate exact phrase in Word body');
      }
    }
  };

  const handleAddComment = async (issue: QAIssue) => {
    if (hostInfo?.isOfficeHost && hostInfo.hostType === 'Word') {
      const commentMsg = issue.suggestedText
        ? `${issue.title} — ${issue.description} Suggested: "${issue.suggestedText}"`
        : `${issue.title} — ${issue.description}`;
      const ok = await addCommentInNativeWord(issue.originalText, commentMsg);
      showToast(ok ? 'Added margin comment in Word' : 'Could not attach comment to range');
    } else {
      showToast('Margin comments apply when open inside Word');
    }
  };

  const handleFixIssue = async (issue: QAIssue) => {
    if (!issue.suggestedText) return;

    if (hostInfo?.isOfficeHost && hostInfo.hostType === 'Word') {
      const fixed = await fixInNativeWord(issue.originalText, issue.suggestedText);
      if (fixed) {
        setContent(applySingleFix(content, issue));
        showToast('Replaced text in Microsoft Word');
        return;
      }
    }

    setContent(applySingleFix(content, issue));
    showToast('Applied fix to document text');
  };

  const handleAutoFixAll = async () => {
    const autoIssues = issues.filter((i) => i.autoApplicable && i.suggestedText);
    if (autoIssues.length === 0) return;

    if (hostInfo?.isOfficeHost && hostInfo.hostType === 'Word') {
      const batchResult = await fixBatchInNativeWord(
        autoIssues.map((i) => ({
          originalText: i.originalText,
          replacementText: i.suggestedText || '',
        }))
      );
      const { updatedText } = applyAllVerifiedFixes(content, issues);
      setContent(updatedText);
      showToast(
        batchResult.failedCount > 0
          ? `Fixed ${batchResult.appliedCount} in Word (${batchResult.failedCount} skipped)`
          : `Auto-corrected ${batchResult.appliedCount} issues in Word`
      );
      return;
    }

    const { updatedText, appliedCount } = applyAllVerifiedFixes(content, issues);
    setContent(updatedText);
    showToast(`Auto-corrected ${appliedCount} verified issues`);
  };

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

  const filteredIssues =
    activeCategory === 'all' ? issues : issues.filter((i) => i.category === activeCategory);

  const autoFixableCount = issues.filter((i) => i.autoApplicable && i.suggestedText).length;

  return (
    <div className="w-full h-screen bg-slate-50 flex flex-col font-sans select-none overflow-hidden">
      {/* Taskpane Top Header */}
      <div className="bg-gradient-to-r from-[#1E40AF] to-[#312E81] text-white p-3 flex items-center justify-between shadow-xs shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <div className="w-7 h-7 rounded-lg bg-white/15 flex items-center justify-center shrink-0">
            <ShieldCheck className="w-4 h-4 text-amber-300" />
          </div>
          <div className="min-w-0">
            <h1 className="text-xs font-bold leading-none truncate">DocuVerify Word QA</h1>
            <p className="text-[10px] text-blue-200 mt-0.5 flex items-center gap-1 truncate">
              <span
                className={`w-1.5 h-1.5 rounded-full shrink-0 ${
                  hostInfo?.isOfficeHost ? 'bg-emerald-400' : 'bg-amber-400'
                }`}
              />
              <span className="truncate">
                {hostInfo?.isOfficeHost ? `Connected to ${hostInfo.hostType}` : 'Word Taskpane Bridge'}
              </span>
            </p>
          </div>
        </div>

        <div className="flex items-center gap-1 shrink-0">
          <button
            onClick={handleRunAiAudit}
            disabled={isAiScanning || !content.trim()}
            className="p-1.5 rounded-lg bg-white/10 hover:bg-white/20 transition text-amber-200 disabled:opacity-50"
            title="Run Gemini 4 Flash Deep Audit"
          >
            {isAiScanning ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Sparkles className="w-3.5 h-3.5" />}
          </button>
          <button
            onClick={() => setShowSettingsPanel((v) => !v)}
            className={`p-1.5 rounded-lg transition text-white ${
              showSettingsPanel ? 'bg-white/25' : 'bg-white/10 hover:bg-white/20'
            }`}
            title="Taskpane Audit Settings"
          >
            <SlidersHorizontal className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={handleSyncFromWord}
            disabled={isReadingHost}
            className="p-1.5 rounded-lg bg-white/10 hover:bg-white/20 transition text-white"
            title="Re-read active document & tables from Word"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${isReadingHost ? 'animate-spin' : ''}`} />
          </button>
          <button
            onClick={onExitTaskpaneMode}
            className="p-1.5 rounded-lg bg-white/10 hover:bg-white/20 transition text-white"
            title="Open Full DocuVerify Studio"
          >
            <ArrowLeft className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {/* Toast Alert */}
      {toastMessage && (
        <div className="bg-emerald-600 text-white px-3 py-1.5 text-[11px] font-semibold flex items-center justify-center gap-1.5 shrink-0">
          <Check className="w-3 h-3 shrink-0" />
          <span className="truncate">{toastMessage}</span>
        </div>
      )}

      {/* Compact Taskpane Settings Drawer */}
      {showSettingsPanel && (
        <div className="bg-slate-100 border-b border-slate-200 p-3 space-y-2.5 text-xs shrink-0">
          <div className="flex items-center justify-between">
            <span className="font-bold text-slate-800 text-[11px] uppercase tracking-wider">Audit Profile</span>
            <div className="flex gap-1">
              <button
                onClick={() => updateConfig({ ...DEFAULT_RULE_CONFIG, customIgnoredTerms: activeConfig.customIgnoredTerms })}
                className="px-2 py-0.5 rounded bg-white border border-slate-300 text-[10px] font-semibold text-slate-700 hover:bg-slate-50"
              >
                Standard
              </button>
              <button
                onClick={() =>
                  updateConfig({
                    ...activeConfig,
                    deepScan: true,
                    checkTableMath: true,
                    checkTimelineCausality: true,
                    checkCitationIntegrity: true,
                    checkNumbersWithCommas: true,
                  })
                }
                className="px-2 py-0.5 rounded bg-blue-600 text-[10px] font-semibold text-white hover:bg-blue-700"
              >
                Strict Assurance
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-1.5 text-[11px]">
            {[
              { key: 'checkTableMath', label: 'Table Math' },
              { key: 'checkTimelineCausality', label: 'Timeline Logic' },
              { key: 'checkCitationIntegrity', label: 'Citations & Photos' },
              { key: 'deepScan', label: 'Deep Forensic Scan' },
            ].map(({ key, label }) => {
              const checked = Boolean((activeConfig as any)[key]);
              return (
                <label
                  key={key}
                  className="flex items-center gap-1.5 bg-white px-2 py-1 rounded border border-slate-200 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    checked={checked}
                    onChange={(e) => updateConfig({ ...activeConfig, [key]: e.target.checked })}
                    className="rounded text-blue-600"
                  />
                  <span className="text-slate-700 font-medium truncate">{label}</span>
                </label>
              );
            })}
          </div>

          {(activeConfig.customIgnoredTerms?.length || 0) > 0 && (
            <div className="text-[10px] text-slate-500 flex items-center justify-between pt-0.5">
              <span>{activeConfig.customIgnoredTerms?.length} custom ignored term(s)</span>
              <button
                onClick={() => updateConfig({ ...activeConfig, customIgnoredTerms: [] })}
                className="text-rose-600 hover:underline font-semibold"
              >
                Clear dictionary
              </button>
            </div>
          )}
        </div>
      )}

      {/* Document & Health Overview */}
      <div className="bg-white border-b border-slate-200 p-3 space-y-2 shrink-0">
        <div className="flex items-center justify-between gap-2 text-xs">
          <div className="min-w-0">
            <span className="font-bold text-slate-800 truncate block" title={filename}>
              {filename}
            </span>
            {tableCount > 0 && (
              <span className="text-[10px] text-slate-500 inline-flex items-center gap-1 mt-0.5 tabular-nums">
                <Table2 className="w-3 h-3 text-blue-600" />
                {tableCount} Word {tableCount === 1 ? 'table' : 'tables'} indexed
              </span>
            )}
          </div>
          <span
            className={`px-2 py-0.5 rounded text-[11px] font-bold shrink-0 tabular-nums ${
              stats.qualityScore >= 85
                ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                : stats.qualityScore >= 70
                ? 'bg-amber-50 text-amber-700 border border-amber-200'
                : 'bg-rose-50 text-rose-700 border border-rose-200'
            }`}
          >
            Score {stats.qualityScore}/100
          </span>
        </div>

        {/* Category Filter Tabs */}
        <div className="flex items-center gap-1 overflow-x-auto py-0.5">
          {availableCategories.map((cat) => (
            <button
              key={cat}
              onClick={() => setActiveCategory(cat)}
              className={`px-2 py-0.5 rounded text-[10px] font-bold transition whitespace-nowrap tabular-nums ${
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

      {/* Issues List */}
      <div className="flex-1 p-2.5 overflow-y-auto space-y-2">
        {filteredIssues.length === 0 ? (
          <div className="py-12 text-center text-slate-400 space-y-2">
            <CheckCircle2 className="w-8 h-8 text-emerald-500 mx-auto" />
            <p className="text-xs font-bold text-slate-700">Document Verified</p>
            <p className="text-[11px] text-slate-500 px-4">
              Zero critical inconsistencies detected in this view.
            </p>
          </div>
        ) : (
          filteredIssues.map((issue) => {
            const isSelected = issue.id === selectedIssueId;
            return (
              <div
                key={issue.id}
                onClick={() => handleSelectIssue(issue)}
                className={`p-2.5 rounded-xl border transition cursor-pointer text-xs space-y-1.5 ${
                  isSelected
                    ? 'bg-white border-blue-500 shadow-sm ring-1 ring-blue-500'
                    : 'bg-white border-slate-200 hover:border-slate-300'
                }`}
              >
                <div className="flex items-start justify-between gap-1.5">
                  <span className="font-bold text-slate-900 text-[11px] leading-tight">
                    {issue.title}
                  </span>
                  <span
                    className={`text-[9px] font-bold px-1.5 py-0.5 rounded capitalize shrink-0 ${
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

                <p className="text-[10px] text-slate-600 leading-snug">{issue.description}</p>

                <div className="space-y-1 pt-0.5 text-[10px] font-mono">
                  <div className="bg-rose-50 text-rose-800 p-1 rounded border border-rose-100 break-words">
                    {issue.originalText}
                  </div>
                  {issue.suggestedText && (
                    <div className="bg-emerald-50 text-emerald-800 p-1 rounded border border-emerald-100 font-semibold flex items-center justify-between gap-1">
                      <span className="break-words">{issue.suggestedText}</span>
                      <Check className="w-2.5 h-2.5 text-emerald-600 shrink-0" />
                    </div>
                  )}
                </div>

                {/* Word Actions Bar */}
                <div className="pt-1 flex items-center gap-1 flex-wrap">
                  {issue.suggestedText && (
                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        handleFixIssue(issue);
                      }}
                      className="flex-1 min-w-[90px] py-1 px-2 bg-blue-600 hover:bg-blue-700 text-white font-bold rounded-lg transition flex items-center justify-center gap-1 text-[10px]"
                    >
                      <Zap className="w-2.5 h-2.5" />
                      <span>Fix in Word</span>
                    </button>
                  )}

                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      handleSelectIssue(issue);
                    }}
                    className="py-1 px-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold rounded-lg transition flex items-center gap-1 text-[10px]"
                    title="Locate & highlight in Word"
                  >
                    <Search className="w-2.5 h-2.5" />
                    <span>Locate</span>
                  </button>

                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      handleAddComment(issue);
                    }}
                    className="py-1 px-2 bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-200 font-semibold rounded-lg transition flex items-center gap-1 text-[10px]"
                    title="Insert Word review comment"
                  >
                    <MessageSquarePlus className="w-2.5 h-2.5" />
                    <span>Comment</span>
                  </button>

                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      addIgnoredTerm(issue.originalText);
                    }}
                    className="py-1 px-1.5 bg-slate-100 hover:bg-slate-200 text-slate-500 rounded-lg transition"
                    title="Always ignore this term"
                  >
                    <BookmarkMinus className="w-2.5 h-2.5" />
                  </button>
                </div>
              </div>
            );
          })
        )}
      </div>

      {/* Taskpane Sticky Footer Actions */}
      <div className="p-2.5 bg-white border-t border-slate-200 space-y-1.5 shrink-0">
        <button
          onClick={handleAutoFixAll}
          disabled={autoFixableCount === 0}
          className="w-full py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-xl shadow-xs transition flex items-center justify-center gap-1.5 disabled:opacity-50 tabular-nums"
        >
          <Wand2 className="w-3 h-3" />
          <span>Auto-Fix All ({autoFixableCount})</span>
        </button>

        <button
          onClick={onExitTaskpaneMode}
          className="w-full py-1 text-center text-[10px] font-semibold text-slate-500 hover:text-slate-800 transition"
        >
          Open Full Studio Window &rarr;
        </button>
      </div>
    </div>
  );
};
