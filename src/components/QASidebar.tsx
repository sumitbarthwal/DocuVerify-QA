import React, { useState } from 'react';
import {
  Check,
  X,
  CheckCircle2,
  Search,
  Crosshair,
  Loader2,
  ScanText,
} from 'lucide-react';
import { QAIssue, QACategory, QASeverity } from '../types';

interface QASidebarProps {
  issues: QAIssue[];
  onApplyIssue: (issue: QAIssue) => void;
  onIgnoreIssue: (issueId: string) => void;
  onApplyAllVerified: () => void;
  onApplyCategory: (category: QACategory) => void;
  selectedIssueId: string | null;
  onSelectIssue: (id: string | null) => void;
  onTriggerAiScan?: () => void;
  isAiScanning?: boolean;
  onTriggerOcrScan?: () => void;
  isOcrScanning?: boolean;
  onAddCustomDictionaryTerm?: (term: string) => void;
}

export const QASidebar: React.FC<QASidebarProps> = ({
  issues,
  onApplyIssue,
  onIgnoreIssue,
  onApplyAllVerified,
  onApplyCategory,
  selectedIssueId,
  onSelectIssue,
  onTriggerAiScan,
  isAiScanning = false,
  onTriggerOcrScan,
  isOcrScanning = false,
  onAddCustomDictionaryTerm,
}) => {
  const [selectedCategory, setSelectedCategory] = useState<QACategory | 'all'>('all');
  const [searchFilter, setSearchFilter] = useState('');
  const [severityFilter, setSeverityFilter] = useState<QASeverity | 'all'>('all');

  const activeIssues = issues.filter((i) => !i.ignored && !i.applied);

  const displayedIssues = activeIssues.filter((issue) => {
    if (selectedCategory !== 'all') {
      if (selectedCategory === 'grammar' && issue.category !== 'grammar' && issue.category !== 'typography') return false;
      if (selectedCategory !== 'grammar' && issue.category !== selectedCategory) return false;
    }
    if (severityFilter !== 'all' && issue.severity !== severityFilter) {
      return false;
    }
    if (searchFilter) {
      const q = searchFilter.toLowerCase();
      if (
        !issue.title.toLowerCase().includes(q) &&
        !issue.description.toLowerCase().includes(q) &&
        !issue.originalText.toLowerCase().includes(q)
      ) {
        return false;
      }
    }
    return true;
  });

  const autoApplicableCount = activeIssues.filter(
    (i) => i.autoApplicable && i.suggestedText !== i.originalText
  ).length;

  const dataContinuityIssues = activeIssues.filter((i) => i.category === 'data-continuity');
  const grammarIssues = activeIssues.filter((i) => i.category === 'grammar' || i.category === 'typography');
  const uniformityIssues = activeIssues.filter((i) => i.category === 'uniformity');
  const placeholderIssues = activeIssues.filter((i) => i.category === 'placeholder');

  const dataContinuityApplicable = dataContinuityIssues.filter((i) => i.autoApplicable && i.suggestedText !== i.originalText).length;
  const grammarApplicable = grammarIssues.filter((i) => i.autoApplicable && i.suggestedText !== i.originalText).length;
  const uniformityApplicable = uniformityIssues.filter((i) => i.autoApplicable && i.suggestedText !== i.originalText).length;
  const placeholderApplicable = placeholderIssues.filter((i) => i.autoApplicable && i.suggestedText !== i.originalText).length;

  const displayedDataContinuity = displayedIssues.filter((i) => i.category === 'data-continuity');
  const displayedGrammar = displayedIssues.filter((i) => i.category === 'grammar' || i.category === 'typography');
  const displayedUniformity = displayedIssues.filter((i) => i.category === 'uniformity');
  const displayedPlaceholder = displayedIssues.filter((i) => i.category === 'placeholder');

  return (
    <div className="flex flex-col h-full bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
      {/* Compact Header */}
      <div className="p-3 border-b border-slate-200 bg-slate-50/70 shrink-0">
        <div className="flex items-center justify-between gap-2 mb-2.5">
          <div className="flex items-center gap-2">
            <h2 className="font-bold text-slate-900 text-sm tracking-tight">Document Issues</h2>
            <span className="text-xs font-semibold text-slate-500 tabular-nums">({activeIssues.length})</span>
          </div>

          <div className="flex items-center gap-1.5">
            {onTriggerOcrScan && (
              <button
                type="button"
                onClick={onTriggerOcrScan}
                disabled={isOcrScanning}
                className="px-2 py-1 text-xs font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded-md transition flex items-center gap-1 disabled:opacity-50 whitespace-nowrap"
                title="Run OCR on document photographs and cross-check calculations & text"
              >
                {isOcrScanning ? (
                  <Loader2 className="w-3 h-3 animate-spin text-blue-600" />
                ) : (
                  <ScanText className="w-3 h-3 text-blue-600" />
                )}
                <span>{isOcrScanning ? 'OCR...' : 'Scan Photos'}</span>
              </button>
            )}

            {onTriggerAiScan && (
              <button
                type="button"
                onClick={onTriggerAiScan}
                disabled={isAiScanning}
                className="px-2 py-1 text-xs font-medium text-slate-700 bg-white hover:bg-slate-100 border border-slate-200 rounded-md transition flex items-center gap-1 disabled:opacity-50 whitespace-nowrap"
              >
                {isAiScanning && <Loader2 className="w-3 h-3 animate-spin text-blue-600" />}
                <span>{isAiScanning ? 'Checking...' : 'AI Check'}</span>
              </button>
            )}
          </div>
        </div>

        {/* Batch Auto-Apply */}
        {autoApplicableCount > 0 ? (
          <button
            id="btn-auto-apply-verified"
            type="button"
            onClick={onApplyAllVerified}
            className="w-full flex items-center justify-center gap-1.5 py-2 px-3 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-semibold text-xs transition cursor-pointer"
          >
            <Check className="w-3.5 h-3.5" />
            <span>Apply All Fixes ({autoApplicableCount})</span>
          </button>
        ) : (
          <div className="text-xs text-slate-500 py-1.5 flex items-center gap-1.5 justify-center bg-slate-100 rounded-lg">
            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
            <span>{activeIssues.length === 0 ? 'No issues detected' : 'Review items below'}</span>
          </div>
        )}

        {/* Category Filter Tabs */}
        <div className="flex items-center gap-1 mt-2.5 overflow-x-auto pb-0.5 text-xs no-scrollbar">
          <button
            type="button"
            onClick={() => setSelectedCategory('all')}
            className={`px-2 py-1 rounded-md font-medium shrink-0 transition ${
              selectedCategory === 'all' ? 'bg-slate-900 text-white' : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            All ({activeIssues.length})
          </button>
          <button
            type="button"
            onClick={() => setSelectedCategory('data-continuity')}
            className={`px-2 py-1 rounded-md font-medium shrink-0 transition ${
              selectedCategory === 'data-continuity' ? 'bg-blue-600 text-white' : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            Data ({dataContinuityIssues.length})
          </button>
          <button
            type="button"
            onClick={() => setSelectedCategory('grammar')}
            className={`px-2 py-1 rounded-md font-medium shrink-0 transition ${
              selectedCategory === 'grammar' ? 'bg-emerald-600 text-white' : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            Grammar ({grammarIssues.length})
          </button>
          <button
            type="button"
            onClick={() => setSelectedCategory('uniformity')}
            className={`px-2 py-1 rounded-md font-medium shrink-0 transition ${
              selectedCategory === 'uniformity' ? 'bg-purple-600 text-white' : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            Style ({uniformityIssues.length})
          </button>
          <button
            type="button"
            onClick={() => setSelectedCategory('placeholder')}
            className={`px-2 py-1 rounded-md font-medium shrink-0 transition ${
              selectedCategory === 'placeholder' ? 'bg-rose-600 text-white' : 'text-slate-600 hover:bg-slate-200/60'
            }`}
          >
            Draft ({placeholderIssues.length})
          </button>
        </div>

        {/* Search & Severity Filter */}
        <div className="flex items-center gap-2 mt-2">
          <div className="relative flex-1">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              placeholder="Filter issues..."
              value={searchFilter}
              onChange={(e) => setSearchFilter(e.target.value)}
              className="w-full bg-white border border-slate-200 rounded-md pl-8 pr-2 py-1 text-xs text-slate-800 placeholder:text-slate-400 outline-hidden focus:border-blue-400"
            />
          </div>
          <select
            value={severityFilter}
            onChange={(e) => setSeverityFilter(e.target.value as any)}
            className="bg-white border border-slate-200 rounded-md px-2 py-1 text-xs text-slate-700 outline-hidden"
          >
            <option value="all">All</option>
            <option value="critical">Critical</option>
            <option value="warning">Warning</option>
            <option value="suggestion">Suggestion</option>
          </select>
        </div>
      </div>

      {/* Issues List */}
      <div className="flex-1 p-3 overflow-y-auto space-y-4 bg-slate-50/40">
        {displayedIssues.length === 0 ? (
          <div className="h-52 flex flex-col items-center justify-center text-center p-6 text-slate-500">
            <CheckCircle2 className="w-8 h-8 text-emerald-500 mb-2" />
            <p className="font-medium text-slate-700 text-sm">
              {activeIssues.length === 0 ? 'No issues found' : 'No matching issues'}
            </p>
          </div>
        ) : selectedCategory !== 'all' ? (
          <div className="space-y-2.5">
            {((selectedCategory === 'data-continuity' && dataContinuityApplicable > 0) ||
              (selectedCategory === 'grammar' && grammarApplicable > 0) ||
              (selectedCategory === 'uniformity' && uniformityApplicable > 0) ||
              (selectedCategory === 'placeholder' && placeholderApplicable > 0)) && (
              <div className="flex items-center justify-between px-2 py-1.5 bg-white border border-slate-200 rounded-lg">
                <span className="text-xs font-medium text-slate-600">{displayedIssues.length} items</span>
                <button
                  id={`btn-apply-all-${selectedCategory}`}
                  type="button"
                  onClick={() => onApplyCategory(selectedCategory)}
                  className="px-2.5 py-1 rounded text-xs font-semibold bg-blue-600 hover:bg-blue-700 text-white transition"
                >
                  Fix Category
                </button>
              </div>
            )}

            {displayedIssues.map((issue) => (
              <IssueCard
                key={issue.id}
                issue={issue}
                isSelected={issue.id === selectedIssueId}
                onSelect={() => onSelectIssue(issue.id)}
                onApply={() => onApplyIssue(issue)}
                onIgnore={() => onIgnoreIssue(issue.id)}
                onAddToDictionary={onAddCustomDictionaryTerm}
              />
            ))}
          </div>
        ) : (
          <div className="space-y-4">
            {displayedDataContinuity.length > 0 && (
              <CategoryGroup
                title="Data & Calculations"
                count={displayedDataContinuity.length}
                applicable={dataContinuityApplicable}
                onApplyAll={() => onApplyCategory('data-continuity')}
                buttonId="btn-apply-all-data-continuity"
                issues={displayedDataContinuity}
                selectedIssueId={selectedIssueId}
                onSelectIssue={onSelectIssue}
                onApplyIssue={onApplyIssue}
                onIgnoreIssue={onIgnoreIssue}
                onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
              />
            )}

            {displayedGrammar.length > 0 && (
              <CategoryGroup
                title="Grammar & Spelling"
                count={displayedGrammar.length}
                applicable={grammarApplicable}
                onApplyAll={() => onApplyCategory('grammar')}
                buttonId="btn-apply-all-grammar"
                issues={displayedGrammar}
                selectedIssueId={selectedIssueId}
                onSelectIssue={onSelectIssue}
                onApplyIssue={onApplyIssue}
                onIgnoreIssue={onIgnoreIssue}
                onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
              />
            )}

            {displayedUniformity.length > 0 && (
              <CategoryGroup
                title="Style & Formatting"
                count={displayedUniformity.length}
                applicable={uniformityApplicable}
                onApplyAll={() => onApplyCategory('uniformity')}
                buttonId="btn-apply-all-uniformity"
                issues={displayedUniformity}
                selectedIssueId={selectedIssueId}
                onSelectIssue={onSelectIssue}
                onApplyIssue={onApplyIssue}
                onIgnoreIssue={onIgnoreIssue}
                onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
              />
            )}

            {displayedPlaceholder.length > 0 && (
              <CategoryGroup
                title="Draft Placeholders"
                count={displayedPlaceholder.length}
                applicable={placeholderApplicable}
                onApplyAll={() => onApplyCategory('placeholder')}
                buttonId="btn-apply-all-placeholder"
                issues={displayedPlaceholder}
                selectedIssueId={selectedIssueId}
                onSelectIssue={onSelectIssue}
                onApplyIssue={onApplyIssue}
                onIgnoreIssue={onIgnoreIssue}
                onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
              />
            )}
          </div>
        )}
      </div>
    </div>
  );
};

function CategoryGroup({
  title,
  count,
  applicable,
  onApplyAll,
  buttonId,
  issues,
  selectedIssueId,
  onSelectIssue,
  onApplyIssue,
  onIgnoreIssue,
  onAddCustomDictionaryTerm,
}: {
  title: string;
  count: number;
  applicable: number;
  onApplyAll: () => void;
  buttonId: string;
  issues: QAIssue[];
  selectedIssueId: string | null;
  onSelectIssue: (id: string | null) => void;
  onApplyIssue: (issue: QAIssue) => void;
  onIgnoreIssue: (id: string) => void;
  onAddCustomDictionaryTerm?: (term: string) => void;
}) {
  return (
    <div className="space-y-2">
      <div className="flex items-center justify-between px-1">
        <span className="text-xs font-semibold text-slate-700">
          {title} <span className="text-slate-400 font-normal tabular-nums">({count})</span>
        </span>
        {applicable > 0 && (
          <button
            id={buttonId}
            type="button"
            onClick={onApplyAll}
            className="text-[11px] font-semibold text-blue-600 hover:text-blue-800 hover:underline cursor-pointer"
          >
            Apply all ({applicable})
          </button>
        )}
      </div>
      <div className="space-y-2">
        {issues.map((issue) => (
          <IssueCard
            key={issue.id}
            issue={issue}
            isSelected={issue.id === selectedIssueId}
            onSelect={() => onSelectIssue(issue.id)}
            onApply={() => onApplyIssue(issue)}
            onIgnore={() => onIgnoreIssue(issue.id)}
            onAddToDictionary={onAddCustomDictionaryTerm}
          />
        ))}
      </div>
    </div>
  );
}

interface IssueCardProps {
  key?: React.Key;
  issue: QAIssue;
  isSelected: boolean;
  onSelect: () => void;
  onApply: () => void;
  onIgnore: () => void;
  onAddToDictionary?: (term: string) => void;
}

function IssueCard({
  issue,
  isSelected,
  onSelect,
  onApply,
  onIgnore,
  onAddToDictionary,
}: IssueCardProps) {
  const severityDotColor =
    issue.severity === 'critical'
      ? 'bg-rose-500'
      : issue.severity === 'warning'
      ? 'bg-amber-500'
      : 'bg-blue-500';

  const severityTextColor =
    issue.severity === 'critical'
      ? 'text-rose-700'
      : issue.severity === 'warning'
      ? 'text-amber-700'
      : 'text-blue-700';

  return (
    <div
      id={`issue-card-${issue.id}`}
      onClick={onSelect}
      className={`bg-white rounded-lg border p-3 transition cursor-pointer ${
        isSelected
          ? 'border-blue-500 ring-2 ring-blue-100'
          : 'border-slate-200 hover:border-slate-300'
      }`}
    >
      {/* Top Meta Row */}
      <div className="flex items-center justify-between gap-2 mb-1 text-[11px]">
        <div className="flex items-center gap-1.5 min-w-0">
          <span className={`w-1.5 h-1.5 rounded-full shrink-0 ${severityDotColor}`} />
          <span className={`font-semibold capitalize ${severityTextColor}`}>{issue.severity}</span>
          <span className="text-slate-300">•</span>
          {issue.sourceType === 'image-ocr' ? (
            <span className="font-mono text-slate-500 tabular-nums truncate">
              Photo {(issue.imageIndex ?? 0) + 1} · OCR
              {issue.startOffset >= 0 ? ` · Line ${issue.lineNumber}` : ''}
            </span>
          ) : (
            <span className="font-mono text-slate-400 tabular-nums">Line {issue.lineNumber}</span>
          )}
        </div>

        <span className="inline-flex items-center gap-1 text-blue-600 font-medium shrink-0">
          <Crosshair className="w-3 h-3" />
          <span>{issue.sourceType === 'image-ocr' && issue.startOffset < 0 ? 'View Photo' : 'Locate'}</span>
        </span>
      </div>

      {/* Title & Description */}
      <h4 className="text-xs font-semibold text-slate-900 leading-snug">{issue.title}</h4>
      <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">{issue.description}</p>

      {/* Original -> Suggested */}
      {issue.originalText && issue.suggestedText !== undefined && (
        <div className="my-2 p-2 bg-slate-50 rounded border border-slate-100 text-xs font-mono space-y-1">
          <div className="text-rose-700 line-through break-all">{issue.originalText}</div>
          {issue.suggestedText ? (
            <div className="text-emerald-700 font-semibold break-all">{issue.suggestedText}</div>
          ) : (
            <div className="text-[11px] text-slate-400 italic">[Remove]</div>
          )}
        </div>
      )}

      {/* Actions */}
      <div
        className="flex items-center justify-end gap-2 pt-1.5 border-t border-slate-100"
        onClick={(e) => e.stopPropagation()}
      >
        {onAddToDictionary &&
          issue.originalText &&
          issue.originalText.trim().length >= 2 &&
          issue.originalText.trim().length <= 40 && (
            <button
              type="button"
              onClick={() => onAddToDictionary(issue.originalText.trim())}
              className="mr-auto px-1.5 py-0.5 text-[11px] text-slate-500 hover:text-blue-700 rounded transition whitespace-nowrap"
            >
              Ignore always
            </button>
          )}
        <button
          type="button"
          onClick={onIgnore}
          className="px-2 py-1 text-xs text-slate-500 hover:text-slate-800 hover:bg-slate-100 rounded transition flex items-center gap-1 whitespace-nowrap"
        >
          <X className="w-3 h-3" />
          <span>Ignore</span>
        </button>

        {issue.autoApplicable && (
          <button
            id={`btn-apply-fix-${issue.id}`}
            type="button"
            onClick={onApply}
            className="px-2.5 py-1 text-xs bg-emerald-600 hover:bg-emerald-700 text-white rounded font-medium transition flex items-center gap-1 whitespace-nowrap"
          >
            <Check className="w-3 h-3" />
            <span>Apply Fix</span>
          </button>
        )}
      </div>
    </div>
  );
}
